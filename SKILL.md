---
name: oracle-doc-exporter
description: 当用户要求抓取 Oracle Cloud Generative AI「Compatible Models for Import」官方文档并导出 Excel 时使用。默认使用 Codex bundled Python，缺失依赖安装到项目目录的 `python-packages`；从 OC1 模型页发现厂商子页面，并另导出 OC1 区域硬件矩阵。模型明细包含模型类型、类别、家族、Hugging Face Model ID、Capability、最小集群规格和 Frankfurt (OC1) 可用状态。
---

# Oracle 兼容导入模型 → Excel 导出

## 适用范围

当用户要求从 Oracle 官方兼容导入模型文档抓取兼容导入模型并导出 Excel 时使用。模型数据默认入口为 OC1 页面：

```text
https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models-OC1.htm
```

硬件规格来源页面：https://docs.oracle.com/en-us/iaas/Content/generative-ai/hardware-unit-shapes-imported-models.htm

除非用户明确要求，否则不要凭记忆补充模型数据，不要使用搜索结果替代官方页面，也不要临时编写另一套解析脚本。

## 固定运行时和依赖流程

本技能默认在 Codex 中运行，因此**只使用 Codex bundled Python**，不再反复搜索或尝试 uv、用户目录 Python、`py -3`、`python3`、winget 或其它 Python 安装方法。

1. 调用 Codex 的 `load_workspace_dependencies`，读取其中提供的 bundled Python executable 路径，并将该路径记为 `<BUNDLED_PY>`。
2. 不要递归搜索用户目录或 `Program Files` 来猜测 Python 路径；以 `load_workspace_dependencies` 返回的路径为准。
3. 使用当前项目目录的普通 `python-packages` 目录，不使用点开头目录或用户级缓存目录；每次新建命令进程都要重新设置该目录的 `PYTHONPATH`，不能依赖上一条命令留下的环境变量。
4. 使用 `<BUNDLED_PY>` 检查以下模块，并建立模块名到安装包名的映射：
   - `requests` → `requests`
   - `bs4` → `beautifulsoup4`
   - `pandas` → `pandas`
   - `openpyxl` → `openpyxl`
5. 依赖全部存在时，直接使用 `<BUNDLED_PY>` 运行脚本，不执行 pip 安装。
6. 依赖有缺失时，先向用户说明：
   - 当前使用的 bundled Python 路径；
   - 缺少哪些依赖；
   - 依赖将安装到当前项目目录的 `python-packages`；
   - 安装完成后将继续执行导出。
7. 提示用户后，只安装实际缺失的包，不再重复安装已存在的包：

```powershell
$target = Join-Path (Get-Location) 'python-packages'
$env:PYTHONPATH = $target
$check = 'import importlib.util; print("\n".join([name for name, module in [("requests", "requests"), ("beautifulsoup4", "bs4"), ("pandas", "pandas"), ("openpyxl", "openpyxl")] if importlib.util.find_spec(module) is None]))'
$missing = @(& "<BUNDLED_PY>" -c $check | Where-Object { $_.Trim() })
if ($missing.Count -gt 0) {
  & "<BUNDLED_PY>" -m pip install `
    --disable-pip-version-check `
    --timeout 20 `
    --retries 1 `
    --target $target `
    $missing `
    -v
}
$env:PYTHONPATH = $target
```

如果安装命令需要网络或命令审批，遵守 Codex 的审批流程；不要绕过审批，不要写入用户目录或 bundled runtime 目录。如果 bundled Python 本身无法运行或缺少可用 pip，停止并报告具体错误，不要自行切换到 uv 或其它 Python。

当前项目目录的 `python-packages` 是本技能的依赖安装位置。不要使用 `--user`，不要把依赖安装到用户目录、bundled runtime 或其它全局目录。

## 执行脚本

只能执行技能自带的 `scripts/export_oracle_models.py`，不得临时改写解析逻辑。默认输出必须直接写入项目的 `outputs` 目录：

```text
outputs\OCI_Imported_Models_汇总.xlsx
```

使用方式：

```powershell
$out_xlsx = Join-Path (Get-Location) 'outputs\OCI_Imported_Models_汇总.xlsx'
New-Item -ItemType Directory -Force -Path (Split-Path $out_xlsx) | Out-Null
& "<BUNDLED_PY>" "<skill目录>\scripts\export_oracle_models.py" "<用户指定的URL>" $out_xlsx
```

不要先在项目根目录生成 Excel 后再复制到 `outputs`；脚本应直接以 `outputs` 路径作为输出目标。用户指定自定义文件名时，也默认放入 `outputs` 目录，除非用户明确提供绝对路径。

运行前设置项目内依赖目录：

```powershell
$env:PYTHONPATH = (Join-Path (Get-Location) 'python-packages')
```

脚本会：

- 从 OC1 模型页发现 Oracle 模型类别子页面，不把页面数或记录数当作硬性基线；
- 对瞬时网络错误和 5xx 做有限重试；
- 按表头名称识别列，不依赖固定列顺序；
- 「模型明细」导出六层主结构和 `Available in Frankfurt (OC1)`；该列名不带问号，且不输出 `来源页面`；
- Frankfurt 可用列中的可识别对勾或乱码对勾转换为 `Yes`，可识别的否定标记及 `-` 转换为 `No`；
- 新增「OC1区域硬件」Sheet：只取 `Realm` 为 `OC1` 的行，不输出 `Realm` 和 `Model Catalog`；保留 `Area`、`Region`，并按每种 `Hardware Family` 展开独立列，以 `Yes`/`No` 表示该区域是否具备该硬件；
- 对未知 `Model Capability` 保持类型为 `其他`，同时输出警告，提醒维护者更新 `CAPABILITY_TYPE` 映射表；
- 检查关键字段空值和重复记录；
- 将页面失败区分为 `PARTIAL_SUCCESS`，只有所有模型子页面和硬件页面成功时才输出 `SUCCESS`。

## 结果校验

导出后检查：

1. Excel 包含「模型明细」「汇总统计」和「OC1区域硬件」三个 Sheet；
2. 「模型明细」包含：
   - 类型
   - 模型类别
   - 模型家族
   - Hugging Face Model ID
   - Model Capability
   - Minimum Dedicated AI Cluster Unit Shape
   - Available in Frankfurt (OC1)
3. `Available in Frankfurt (OC1)` 列只输出 `Yes` 或 `No`；源值 `-` 应转换为 `No`，不得残留为 `-` 或乱码；
4. 关键六层模型字段没有空值；
5. 「OC1区域硬件」仅含 `Area`、`Region` 和硬件型号列；数据只来自 `Realm=OC1`，型号列值为 `Yes`/`No`，不得包含 `Realm` 或 `Model Catalog`；
6. 未知 Capability 只可归为「其他」并伴随警告，不得静默吞掉；
7. 有模型或硬件页面失败时，不得把结果描述为完整成功；
8. 不以固定记录数判断成功，记录模型页面数、模型数、硬件区域行数、失败数、未知 Capability 和校验警告。

## 最终汇报

向用户说明：

- Excel 文件路径（应位于项目 `outputs` 目录，且只生成一份）；
- 实际使用的 bundled Python 路径；
- 发现的模型子页面数、模型记录数、硬件区域行数和失败页面数；
- 未知 Capability 和数据校验警告；
- 当前结果是 `SUCCESS` 还是 `PARTIAL_SUCCESS`；
- 依赖是否原本已存在；
- 如果安装了依赖，明确列出项目内 `python-packages` 的绝对路径及其占用空间；
- 如果未安装新依赖，明确写明“未安装新工具/依赖”，并列出 bundled Python 的路径和大小。

安装目录大小必须在最终汇报中给出。Windows PowerShell 可用：

```powershell
$bytes = (Get-ChildItem -LiteralPath $path -Recurse -File -ErrorAction SilentlyContinue |
  Measure-Object -Property Length -Sum).Sum
```

不要报告猜测的安装位置；不存在或未使用的目录写明“未创建/未使用”。

业务提醒：最小集群规格不保证目标区域可用，部署前应查阅 Oracle 的区域硬件规格页面；导入模型的计费和最低使用规则也应以 Oracle 当前官方文档为准，不要把旧版说明当作永久事实。

## 清理

只有用户明确要求清理时，才删除本次运行创建且确认属于本技能的项目目录 `python-packages` 或本次专用临时文件；不要删除 bundled runtime、用户目录或其它共享目录。清理前记录目录大小，清理后汇报删除路径和释放空间。

## 故障排查

- bundled Python 路径问题：重新调用 `load_workspace_dependencies`，不要搜索或切换到其它 Python。
- 依赖缺失：提示用户后，将缺失依赖安装到当前项目目录的 `python-packages`，不要使用 `--user` 或 uv。
- 发现 0 个子页面：保存并检查 OC1 模型页响应，确认不是网络错误页、代理页或 Oracle 页面结构变化。
- 解析 0 条记录：检查表头名称和 HTML 表格结构，不要凭记忆补数据。
- Frankfurt 可用列出现乱码或残留 `-`：确认对勾映射为 `Yes`，且 `-` 映射为 `No`。
- 硬件表为空或型号列不正确：确认硬件页抓取成功、仅筛选 `Realm=OC1`，并核对每个区域行的 Yes/No 展开。
- 出现未知 Capability：保留「其他」，记录原始 Capability，并更新 `CAPABILITY_TYPE` 后重新验证。
- 出现 `PARTIAL_SUCCESS`：查看失败 URL 和错误信息；不要将部分结果当作完整结果。
- Excel 字段为空或重复：检查页面结构变化和表格列映射。


