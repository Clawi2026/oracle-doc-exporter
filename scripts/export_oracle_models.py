#!/usr/bin/env python3
"""Export Oracle OCI compatible imported models to Excel.

Usage:
    python export_oracle_models.py [start_url] [output.xlsx]
"""
import sys
import time
import re
from pathlib import Path
from collections import Counter
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup
import pandas as pd

DEFAULT_URL = "https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models-OC1.htm"
HARDWARE_URL = "https://docs.oracle.com/en-us/iaas/Content/generative-ai/hardware-unit-shapes-imported-models.htm"
DEFAULT_OUT = str(Path("outputs") / "OCI_Imported_Models_汇总.xlsx")
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; oracle-doc-exporter/2.0)"}
MAX_RETRIES = 3
RETRY_DELAYS = (1, 2, 4)

# First-level 类型 is derived from Model Capability.
CAPABILITY_TYPE = {
    "EMBEDDING": "嵌入模型",
    "TEXT_TO_TEXT": "生文模型",
    "IMAGE_TEXT_TO_TEXT": "生文模型",
    "TEXT_TO_IMAGE": "生图模型",
    "IMAGE_TEXT_TO_IMAGE": "生图模型",
    "TEXT_TO_SPEECH": "音频模型",
    "AUDIO_TO_TEXT": "音频模型",
}

SUBPAGE_RE = re.compile(r"^imported-.+-models\.htm$")


def repair_mojibake(value: str) -> str:
    """Repair common UTF-8-as-Latin-1 mojibake, such as â for ✓."""
    value = value or ""
    try:
        repaired = value.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return value
    return repaired if repaired != value else value


def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", repair_mojibake(value)).strip()


def normalize_eu_support(value: str) -> str:
    """Normalize Oracle's EU support marker to Yes/No when recognizable."""
    text = clean_text(value)
    compact = text.casefold().replace(" ", "")
    yes_values = {"✓", "✔", "☑", "yes", "true", "y", "是"}
    no_values = {"✗", "✕", "☒", "✘", "no", "false", "n", "否"}
    if compact in yes_values or any(mark in text for mark in ("✓", "✔", "☑")):
        return "Yes"
    if compact in no_values or any(mark in text for mark in ("✗", "✕", "☒", "✘")):
        return "No"
    return text


def fetch(url: str, session: requests.Session) -> str:
    """Fetch with bounded retry for transient network failures and 5xx responses."""
    last_error = None
    for attempt in range(MAX_RETRIES):
        try:
            response = session.get(url, timeout=60)
            if response.status_code >= 500:
                raise requests.HTTPError(
                    f"HTTP {response.status_code}", response=response
                )
            response.raise_for_status()
            return response.text
        except (requests.RequestException, OSError) as exc:
            last_error = exc
            if attempt < MAX_RETRIES - 1:
                time.sleep(RETRY_DELAYS[attempt])
    raise RuntimeError(f"请求失败（已重试 {MAX_RETRIES} 次）: {url}: {last_error}")


def discover_subpages(start_url: str, session: requests.Session):
    """Discover vendor subpages from the Oracle landing page."""
    soup = BeautifulSoup(fetch(start_url, session), "html.parser")
    seen, items = set(), []
    for anchor in soup.find_all("a", href=True):
        href = urljoin(start_url, anchor["href"]).split("#")[0]
        parsed = urlparse(href)
        filename = parsed.path.rsplit("/", 1)[-1]
        if (
            parsed.netloc.endswith("docs.oracle.com")
            and SUBPAGE_RE.match(filename)
            and href != start_url
            and href not in seen
        ):
            seen.add(href)
            items.append((clean_text(anchor.get_text(" ", strip=True)), href))
    return items


def cell_text(td):
    """Return normalized cell text; list cells are joined with commas."""
    lis = td.find_all("li")
    if lis:
        return ", ".join(clean_text(li.get_text(" ", strip=True)) for li in lis)
    return clean_text(td.get_text(" ", strip=True))


def header_index(table):
    headers = [clean_text(th.get_text(" ", strip=True)) for th in table.find_all("th")]
    normalized = {name.casefold(): i for i, name in enumerate(headers)}
    aliases = {
        "model_id": ("hugging face model id",),
        "capability": ("model capability", "capability"),
        "shapes": (
            "minimum dedicated ai cluster unit shape",
            "minimum dedicated ai cluster unit shapes",
        ),
        "eu": ("available in frankfurt (oc1)?", "supported for eu?", "supported for eu"),
    }
    result = {}
    for key, names in aliases.items():
        for name in names:
            if name.casefold() in normalized:
                result[key] = normalized[name.casefold()]
                break
    return result


def row_cells(tr):
    cells = tr.find_all("td", recursive=False)
    return cells if cells else tr.find_all("td")


def parse_family_page(category: str, url: str, session: requests.Session, unknown_capabilities):
    soup = BeautifulSoup(fetch(url, session), "html.parser")
    records = []
    for table in soup.find_all("table"):
        indexes = header_index(table)
        required = {"model_id", "capability", "shapes"}
        if not required.issubset(indexes):
            continue
        for tr in table.find_all("tr"):
            cells = row_cells(tr)
            if not cells or max(indexes.values()) >= len(cells):
                continue
            model_id_cell = cells[indexes["model_id"]]
            model_id_link = model_id_cell.find("a")
            model_id = (
                clean_text(model_id_link.get_text(" ", strip=True))
                if model_id_link
                else cell_text(model_id_cell)
            )
            capability = cell_text(cells[indexes["capability"]])
            shapes = cell_text(cells[indexes["shapes"]])
            eu_support = normalize_eu_support(cell_text(cells[indexes["eu"]])) if "eu" in indexes else ""
            if not model_id:
                continue
            if capability not in CAPABILITY_TYPE:
                unknown_capabilities.add(capability or "<空值>")
                model_type = "其他"
            else:
                model_type = CAPABILITY_TYPE[capability]
            heading = table.find_previous(["h2", "h3"])
            family = clean_text(heading.get_text(" ", strip=True)) if heading else ""
            records.append({
                "类型": model_type,
                "模型类别": category,
                "模型家族": family,
                "Hugging Face Model ID": model_id,
                "Model Capability": capability,
                "Minimum Dedicated AI Cluster Unit Shape": shapes,
                "Available in Frankfurt (OC1)?": eu_support,
                "来源页面": url,
            })
    return records


def parse_hardware_page(url: str, session: requests.Session):
    """Extract OC1 hardware rows, retaining area, realm, region and family."""
    soup = BeautifulSoup(fetch(url, session), "html.parser")
    records = []
    found_table = False
    for table in soup.find_all("table"):
        headers = [clean_text(th.get_text(" ", strip=True)) for th in table.find_all("th")]
        normalized = {name.casefold(): i for i, name in enumerate(headers)}
        required = {"realm", "region", "hardware family"}
        if not required.issubset(normalized):
            continue
        found_table = True
        caption = table.find("caption")
        area = clean_text(caption.get_text(" ", strip=True)) if caption else ""
        if not area:
            heading = table.find_previous("h2")
            area = clean_text(heading.get_text(" ", strip=True)) if heading else ""
        for suffix in (" Hardware for Imported Models", " Hardware"):
            if area.endswith(suffix):
                area = area[:-len(suffix)].strip()
                break
        for tr in table.find_all("tr"):
            cells = row_cells(tr)
            if not cells or max(normalized.values()) >= len(cells):
                continue
            realm = cell_text(cells[normalized["realm"]])
            if realm.casefold() != "oc1":
                continue
            records.append({
                "Area": area,
                "Region": cell_text(cells[normalized["region"]]),
                "Hardware Family": ",".join(
                    token for token in re.split(
                        r"[\s,]+",
                        cell_text(cells[normalized["hardware family"]]).strip(),
                    ) if token
                ),
            })
    if not found_table:
        raise RuntimeError("未找到包含 Realm、Region 和 Hardware Family 的硬件表格。")
    if not records:
        raise RuntimeError("硬件页面中未找到 Realm 为 OC1 的数据行。")
    return records


def validate_records(df):
    required = [
        "类型", "模型类别", "模型家族", "Hugging Face Model ID",
        "Model Capability", "Minimum Dedicated AI Cluster Unit Shape",
    ]
    issues = []
    for column in required:
        empty = df[column].fillna("").astype(str).str.strip().eq("")
        if empty.any():
            issues.append(f"{column} 有 {int(empty.sum())} 条空值")
    duplicate_keys = ["模型类别", "模型家族", "Hugging Face Model ID"]
    dup_count = int(df.duplicated(duplicate_keys).sum())
    if dup_count:
        issues.append(f"发现 {dup_count} 条重复模型记录")
    return issues


def write_excel(df, hardware_df, out_xlsx):
    Path(out_xlsx).parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        model_details = df.drop(columns=["来源页面"]).rename(
            columns={"Available in Frankfurt (OC1)?": "Available in Frankfurt (OC1)"}
        )
        model_details["Available in Frankfurt (OC1)"] = model_details[
            "Available in Frankfurt (OC1)"
        ].replace("-", "No")
        model_details.to_excel(writer, sheet_name="模型明细", index=False)
        summary = (
            df.groupby(["类型", "模型类别"], dropna=False)
            .size()
            .reset_index(name="模型数量")
            .sort_values(["类型", "模型类别"])
        )
        summary.to_excel(writer, sheet_name="汇总统计", index=False)
        hardware_df.to_excel(writer, sheet_name="OC1区域硬件", index=False)
        wb = writer.book
        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                width = max(len(str(cell.value or "")) for cell in col) + 2
                ws.column_dimensions[col[0].column_letter].width = min(width, 60)


def main():
    start_url = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_URL
    out_xlsx = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_OUT
    session = requests.Session()
    session.headers.update(HEADERS)

    print(f"[1/3] 发现子页面: {start_url}")
    subpages = discover_subpages(start_url, session)
    print(f"      共 {len(subpages)} 个模型类别页面")
    if not subpages:
        print("ERROR: 未发现模型类别子页面，请检查网络响应或 Oracle 页面结构。", file=sys.stderr)
        sys.exit(1)
    for name, url in subpages:
        print(f"      - {name}: {url}")

    print("[2/4] 抓取并解析各子页面 ...")
    all_records, failed = [], []
    unknown_capabilities = set()
    for i, (category, url) in enumerate(subpages, 1):
        print(f"      [{i}/{len(subpages)}] {category}")
        try:
            all_records.extend(parse_family_page(category, url, session, unknown_capabilities))
        except Exception as exc:
            failed.append((category, url, str(exc)))
            print(f"      抓取失败 {url}: {exc}", file=sys.stderr)

    if not all_records:
        print("ERROR: 未解析到任何模型记录，请检查网络或页面结构。", file=sys.stderr)
        sys.exit(1)

    print("[3/4] 抓取 OC1 区域硬件规格 ...")
    hardware_records = []
    try:
        hardware_records = parse_hardware_page(HARDWARE_URL, session)
        print(f"      解析到 {len(hardware_records)} 条 OC1 区域行")
    except Exception as exc:
        failed.append(("OC1 区域硬件", HARDWARE_URL, str(exc)))
        print(f"      硬件表抓取失败 {HARDWARE_URL}: {exc}", file=sys.stderr)
    hardware_raw_df = pd.DataFrame(
        hardware_records,
        columns=["Area", "Region", "Hardware Family"],
    )
    hardware_families = {
        family.strip()
        for value in hardware_raw_df["Hardware Family"].fillna("").astype(str)
        for family in value.split(",")
        if family.strip()
    }

    def hardware_sort_key(name):
        match = re.match(r"^([A-Za-z]+)(\d+)", name)
        if match:
            return (match.group(1).casefold(), int(match.group(2)), name.casefold())
        return (name.casefold(), 0, name.casefold())

    hardware_df = hardware_raw_df[["Area", "Region"]].copy()
    availability = [
        {family.strip() for family in value.split(",") if family.strip()}
        for value in hardware_raw_df["Hardware Family"].fillna("").astype(str)
    ]
    for family in sorted(hardware_families, key=hardware_sort_key):
        hardware_df[family] = [
            "Yes" if family in available else "No" for available in availability
        ]

    df = pd.DataFrame(all_records)
    df = df.sort_values(
        ["类型", "模型类别", "模型家族", "Hugging Face Model ID"]
    ).reset_index(drop=True)
    validation_issues = validate_records(df)

    for capability in sorted(unknown_capabilities):
        print(
            f"WARNING: 发现未映射的 Model Capability: {capability!r}；"
            "当前已归为‘其他’，请维护者更新 CAPABILITY_TYPE 映射表。",
            file=sys.stderr,
        )
    for issue in validation_issues:
        print(f"WARNING: 数据校验: {issue}", file=sys.stderr)

    print(f"[4/4] 写入 Excel: {out_xlsx}（共 {len(df)} 条模型记录）")
    write_excel(df, hardware_df, out_xlsx)

    if failed:
        print(f"PARTIAL_SUCCESS: 已导出 {len(df)} 条记录，但有 {len(failed)} 个页面失败。", file=sys.stderr)
        print(f"失败页面: {failed}", file=sys.stderr)
        return 2
    print(
        f"SUCCESS: 共 {len(df)} 个模型、{df['模型类别'].nunique()} 个模型类别、"
        f"{len(subpages)} 个子页面和 {len(hardware_df)} 条 OC1 硬件行，已导出至 {out_xlsx}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

