---
name: oracle-doc-exporter
description: 当用户要求抓取 Oracle Cloud Generative AI「Compatible Models for Import」官方文档，并将模型整理为 Excel 时使用。默认使用 Codex bundled Python，依赖缺失时安装到用户级 Codex 缓存目录；支持主页面及厂商子页面，保留模型类型、类别、家族、Hugging Face Model ID、Capability、最小集群规格、EU 支持状态和来源页面。
---

# Oracle 兼容导入模型 → Excel 导出

## 适用范围

当用户要求从 Oracle 官方 `imported-models.htm` 及其模型类别子页面抓取兼容导入模型并导出 Excel 时使用。默认入口：

```text
https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm
```

除非用户明确要求，否则不要凭记忆补充模型数据，不要使用搜索结果替代官方页面，也不要临时编写另一套解析脚本。

## 固定运行时和依赖流程

本技能默认在 Codex 中运行，因此**只使用 Codex bundled Python**，不再反复搜索或尝试 uv、用户目录 Python、`py -3`、`python3`、winget 或其它 Python 安装方法。

1. 调用 Codex 的 `load_workspace_dependencies`，读取其中提供的 bundled Python executable 路径，并将该路径记为 `<BUNDLED_PY>`。
2. 不要递归搜索用户目录或 `Program Files` 来猜测 Python 路径；以 `load_workspace_dependencies` 返回的路径为准。
3. 使用用户级 Codex 依赖缓存目录。Windows 默认使用 `$env:LOCALAPPDATA\Codex\oracle-doc-exporter\python-packages`；每次新建命令进程都要重新设置该目录的 `PYTHONPATH`，不能依赖上一条命令留下的环境变量。
4. 使用 `<BUNDLED_PY>` 检查以下模块，并建立模块名到安装包名的映射：
   - `requests` → `requests`
   - `bs4` → `beautifulsoup4`
   - `pandas` → `pandas`
   - `openpyxl` → `openpyxl`
5. 依赖全部存在时，直接使用 `<BUNDLED_PY>` 运行脚本，不执行 pip 安装。
6. 依赖有缺失时，先向用户说明：
   - 当前使用的 bundled Python 路径；
   - 缺少哪些依赖；
   - 依赖将安装到用户级 Codex 缓存目录 `$env:LOCALAPPDATA\Codex\oracle-doc-exporter\python-packages`；
   - 安装完成后将继续执行导出。
7. 提示用户后，只安装实际缺失的包，不再重复安装已存在的包：

```powershell
$target = Join-Path $env:LOCALAPPDATA 'Codex\oracle-doc-exporter\python-packages'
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

用户级 Codex 缓存目录是本技能的依赖安装位置。不要使用 `--user`，不要把依赖安装到项目目录、bundled runtime 或其它全局目录。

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

运行前设置用户级 Codex 缓存目录：

```powershell
$env:PYTHONPATH = (Join-Path $env:LOCALAPPDATA 'Codex\oracle-doc-exporter\python-packages')
```

脚本会：

- 从主页发现 Oracle 模型类别子页面，不把 15 个页面或 120+ 条记录当作硬性基线；
- 对瞬时网络错误和 5xx 做有限重试；
- 按表头名称识别列，不依赖固定列顺序；
- 导出六层主结构，并额外保留 `Supported for EU?` 和 `来源页面`；
- 将可识别的对勾或乱码对勾统一转换为 `Yes`，可识别的否定标记转换为 `No`；
- 对未知 `Model Capability` 保持类型为 `其他`，同时输出警告，提醒维护者更新 `CAPABILITY_TYPE` 映射表；
- 检查关键字段空值和重复记录；
- 将页面失败区分为 `PARTIAL_SUCCESS`，只有所有子页面成功时才输出 `SUCCESS`。

## 结果校验

导出后检查：

1. Excel 至少包含「模型明细」和「汇总统计」两个 Sheet；
2. 「模型明细」包含：
   - 类型
   - 模型类别
   - 模型家族
   - Hugging Face Model ID
   - Model Capability
   - Minimum Dedicated AI Cluster Unit Shape
   - Supported for EU?
   - 来源页面
3. EU 支持列中，对勾应显示为 `Yes`，而不是 `â` 等乱码；
4. 关键六层字段没有空值；
5. 未知 Capability 只可归为「其他」并伴随警告，不得静默吞掉；
6. 有页面失败时，不得把结果描述为完整成功；
7. 不以固定记录数判断成功，记录实际页面数、模型数、失败数、未知 Capability 和校验警告。

## 最终汇报

向用户说明：

- Excel 文件路径（应位于项目 `outputs` 目录，且只生成一份）；
- 实际使用的 bundled Python 路径；
- 发现的子页面数、模型记录数和失败页面数；
- 未知 Capability 和数据校验警告；
- 当前结果是 `SUCCESS` 还是 `PARTIAL_SUCCESS`；
- 依赖是否原本已存在；
- 如果安装了依赖，明确列出用户级 Codex 缓存目录的绝对路径及其占用空间；
- 如果未安装新依赖，明确写明“未安装新工具/依赖”，并列出 bundled Python 的路径和大小。

安装目录大小必须在最终汇报中给出。Windows PowerShell 可用：

```powershell
$bytes = (Get-ChildItem -LiteralPath $path -Recurse -File -ErrorAction SilentlyContinue |
  Measure-Object -Property Length -Sum).Sum
```

不要报告猜测的安装位置；不存在或未使用的目录写明“未创建/未使用”。

业务提醒：最小集群规格不保证目标区域可用，部署前应查阅 Oracle 的区域硬件规格页面；导入模型的计费和最低使用规则也应以 Oracle 当前官方文档为准，不要把旧版说明当作永久事实。

## 清理

只有用户明确要求清理时才删除安装产物。不要自动清理用户级 Codex 依赖缓存。只有用户明确要求清理时，才删除本技能缓存中确认属于本技能的依赖目录或本次专用临时文件；不要删除 bundled runtime 或其它共享目录。清理前记录目录大小，清理后汇报删除路径和释放空间。

## 故障排查

- bundled Python 路径问题：重新调用 `load_workspace_dependencies`，不要搜索或切换到其它 Python。
- 依赖缺失：提示用户后，将缺失依赖安装到用户级 Codex 缓存目录，不要使用 `--user` 或 uv。
- 发现 0 个子页面：保存并检查主页响应，确认不是网络错误页、代理页或 Oracle 页面结构变化。
- 解析 0 条记录：检查表头名称和 HTML 表格结构，不要凭记忆补数据。
- EU 列出现乱码：确认脚本已通过 `normalize_eu_support` 将对勾或乱码对勾转换为 `Yes`。
- 出现未知 Capability：保留「其他」，记录原始 Capability，并更新 `CAPABILITY_TYPE` 后重新验证。
- 出现 `PARTIAL_SUCCESS`：查看失败 URL 和错误信息；不要将部分结果当作完整结果。
- Excel 字段为空或重复：检查页面结构变化和表格列映射。


