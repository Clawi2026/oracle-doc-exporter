#!/usr/bin/env python3
"""export_oracle_models.py — 抓取 OCI Generative AI "Compatible Models for Import" 文档
主页面 + 所有模型家族子页面，解析为六层结构并直接导出 Excel。

用法:
    python3 export_oracle_models.py [起始URL] [输出xlsx]
默认:
    起始URL = https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm
    输出    = OCI_Imported_Models_汇总.xlsx
"""
import sys
import re
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup
import pandas as pd

DEFAULT_URL = "https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm"
DEFAULT_OUT = "OCI_Imported_Models_汇总.xlsx"
HEADERS = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36"}

# 第一层「类型」由第五层 Model Capability 推导
CAPABILITY_TYPE = {
    "EMBEDDING": "嵌入模型",
    "TEXT_TO_TEXT": "生文模型",
    "IMAGE_TEXT_TO_TEXT": "生文模型",
    "TEXT_TO_IMAGE": "生图模型",
    "IMAGE_TEXT_TO_IMAGE": "生图模型",
    "TEXT_TO_SPEECH": "音频模型",
    "AUDIO_TO_TEXT": "音频模型",
}

# 主页面上各「模型类别」子页面链接特征: 文件名形如 imported-<vendor>-models.htm
SUBPAGE_RE = re.compile(r"^imported-.+-models\.htm$")


def fetch(url: str) -> str:
    r = requests.get(url, headers=HEADERS, timeout=60)
    r.raise_for_status()
    return r.text


def discover_subpages(start_url: str):
    """从主页 'Compatible Models' 章节提取模型家族子页面链接（含类别名）。"""
    soup = BeautifulSoup(fetch(start_url), "html.parser")
    seen, items = set(), []
    for a in soup.find_all("a", href=True):
        href = urljoin(start_url, a["href"]).split("#")[0]
        path = urlparse(href).path
        if (
            "docs.oracle.com" in urlparse(href).netloc
            and SUBPAGE_RE.match(path.rsplit("/", 1)[-1])
            and href != start_url
            and href not in seen
        ):
            seen.add(href)
            items.append((a.get_text(strip=True), href))
    return items


def cell_text(td):
    """单元格文本；列表单元格以逗号连接。"""
    lis = td.find_all("li")
    if lis:
        return ", ".join(li.get_text(" ", strip=True) for li in lis)
    return td.get_text(" ", strip=True)


def parse_family_page(category: str, url: str):
    """解析一个模型家族子页面，返回逐模型记录（六层结构）。"""
    soup = BeautifulSoup(fetch(url), "html.parser")
    records = []
    for table in soup.find_all("table"):
        # 跳过没有标准三列表头的表
        header_cells = [th.get_text(strip=True) for th in table.find_all("th")]
        if "Hugging Face Model ID" not in " ".join(header_cells):
            continue
        # 第三层「家族」= 表格上方最近的标题
        heading = table.find_previous(["h2", "h3"])
        family = heading.get_text(strip=True) if heading else ""
        for tr in table.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 3:
                continue
            model_id = cell_text(tds[0])
            capability = cell_text(tds[1])
            shapes = cell_text(tds[2])
            if not model_id:
                continue
            records.append({
                "类型": CAPABILITY_TYPE.get(capability, "其他"),
                "模型类别": category,
                "模型家族": family,
                "Hugging Face Model ID": model_id,
                "Model Capability": capability,
                "Minimum Dedicated AI Cluster Unit Shape": shapes,
                "来源页面": url,
            })
    return records


def main():
    start_url = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_URL
    out_xlsx = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_OUT

    print(f"[1/3] 发现子页面: {start_url}")
    subpages = discover_subpages(start_url)
    print(f"      共 {len(subpages)} 个模型类别页面")
    for name, url in subpages:
        print(f"      - {name}: {url}")

    print("[2/3] 抓取并解析各子页面 ...")
    all_records, failed = [], []
    for i, (category, url) in enumerate(subpages, 1):
        print(f"      [{i}/{len(subpages)}] {category}")
        try:
            all_records.extend(parse_family_page(category, url))
        except Exception as e:
            failed.append((category, url, str(e)))
            print(f"      抓取失败 {url}: {e}", file=sys.stderr)

    if not all_records:
        print("ERROR: 未解析到任何模型记录，请检查网络或页面结构。", file=sys.stderr)
        sys.exit(1)

    df = pd.DataFrame(all_records)
    df = df.sort_values(["类型", "模型类别", "模型家族", "Hugging Face Model ID"]).reset_index(drop=True)

    print(f"[3/3] 写入 Excel: {out_xlsx}（共 {len(df)} 条模型记录）")
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="模型明细", index=False)

        summary = (
            df.groupby(["类型", "模型类别"])
            .size()
            .reset_index(name="模型数量")
            .sort_values(["类型", "模型类别"])
        )
        summary.to_excel(writer, sheet_name="汇总统计", index=False)

        wb = writer.book
        for ws in wb.worksheets:
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col) + 2
                ws.column_dimensions[col[0].column_letter].width = min(width, 60)
            ws.freeze_panes = "A2"

    if failed:
        print(f"WARNING: {len(failed)} 个页面抓取失败: {failed}", file=sys.stderr)
    print(f"SUCCESS: 共 {len(df)} 个模型、{df['模型类别'].nunique()} 个模型类别、"
          f"{len(subpages)} 个子页面，已导出至 {out_xlsx}")


if __name__ == "__main__":
    main()
