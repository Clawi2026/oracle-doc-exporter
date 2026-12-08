---
name: oracle-doc-exporter
description: 当用户要求抓取 Oracle Cloud Generative AI「Compatible Models for Import」官方文档，并将模型整理为 Excel 时使用。支持主页面及厂商子页面，保留模型类型、类别、家族、Hugging Face Model ID、Capability、最小集群规格、EU 支持状态和来源页面。
---

# Oracle 兼容导入模型 → Excel 导出

## 适用范围

当用户要求从 Oracle 官方 `imported-models.htm` 及其模型类别子页面抓取兼容导入模型并导出 Excel 时使用。默认入口：

```text
https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm
```

除非用户明确要求，否则不要凭记忆补充模型数据，不要使用搜索结果替代官方页面，也不要临时编写另一套解析脚本。

## 执行前确认

在执行任何安装、下载或联网命令前，向用户确认安装范围：

> 开始前请确认安装范围：
> A. 全局模式：可复用用户目录中的 uv/依赖缓存；
> B. 项目目录模式：所有本次安装产物和缓存限制在当前项目目录；
> C. 仅使用已有运行时：不安装工具，若现有 Python/uv 不可用则停止。
>
> 如果不确定，推荐选择 B 或 C，不要默认写入用户目录。

这里的 A/B/C 是本次任务的安装范围选择，不要把它当作对 Codex 设置中 Full access 状态的猜测。实际执行前仍须遵守当前工具的文件系统、网络和命令审批结果。

## 运行时选择

按以下顺序探测，找到可用工具后停止继续安装：

1. `uv --version`
2. 常见用户级 uv 路径：`%USERPROFILE%\\.local\\bin\\uv.exe`、`%LOCALAPPDATA%\\Microsoft\\WinGet\\Links\\uv.exe`
3. Codex 当前提供的 bundled Python/Node/工具路径（优先读取当前运行时环境暴露的路径，不要只搜索旧版 `codex-runtimes` 或固定的 `OpenAI.Codex_*\\app\\resources` 路径）
4. `py -3 --version`、`python --version`、`python3 --version`

找到 Python 不代表依赖已经安装。使用 `<PY> -m pip`，不要使用可能指向另一解释器的裸 `pip`。

如果选择 C，禁止安装。若没有可用运行时，停止并报告缺少工具。

## 安装和缓存边界

### 全局模式

只在用户明确选择 A 时使用用户目录。优先复用已有 uv；确需安装时使用官方 uv 发布包、官方安装脚本或 winget 作为降级路径。安装前记录本次创建的文件，不要删除整个用户级目录。

### 项目目录模式

只在用户明确选择 B 时写入当前项目目录，例如：

```powershell
$env:UV_CACHE_DIR = "$PWD\\.uv-cache"
$env:UV_PYTHON_INSTALL_DIR = "$PWD\\.uv-cache\\python"
```

项目模式下不要使用 `--user`，依赖可安装到项目内 `.python-packages`，并通过 `PYTHONPATH` 使用。不要假定 `TEMP` 或 `TMP` 已被重定向；运行前读取其实际值，临时文件优先放在项目内明确创建的目录。

如果网络下载或安装被拒绝，报告需要用户在项目外手动完成的最小步骤；不要绕过审批，不要写入未获授权的路径。

## 执行脚本

只能执行技能自带的 `scripts/export_oracle_models.py`，不得临时改写解析逻辑。默认输出：

```text
OCI_Imported_Models_汇总.xlsx
```

脚本会：

- 从主页发现 Oracle 模型类别子页面，不把 15 个页面或 120+ 条记录当作硬性基线；
- 对瞬时网络错误和 5xx 做有限重试；
- 按表头名称识别列，不依赖固定列顺序；
- 导出六层主结构，并额外保留 `Supported for EU?` 和 `来源页面`；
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
3. 关键六层字段没有空值；
4. 未知 Capability 只可归为「其他」并伴随警告，不得静默吞掉；
5. 有页面失败时，不得把结果描述为完整成功；
6. 不以固定记录数判断成功，记录实际页面数、模型数、失败数、未知 Capability 和校验警告。

## 汇报

向用户说明：

- Excel 文件路径；
- 安装范围和实际使用的工具来源；
- 运行模式（uv、pip 或仅使用已有运行时）；
- 发现的子页面数、模型记录数和失败页面数；
- 未知 Capability 和数据校验警告；
- 当前结果是 SUCCESS 还是 PARTIAL_SUCCESS；
- 本次安装或复用的工具、依赖所在目录，以及每个目录的占用空间。

安装位置和大小必须在最终汇报中明确列出：

- 全局模式：报告实际使用的 uv 路径、依赖/缓存路径，以及各自大小；
- 项目目录模式：报告 `.tools`、`.uv-cache`、`.python-packages` 中实际存在的目录及大小；
- 仅使用已有运行时：报告工具的实际路径和大小，并明确“未安装新工具/依赖”；
- 如果用户选择清理：先记录清理前大小，再报告删除了哪些路径及释放空间；
- 如果某个路径不存在或未使用，写明“未创建/未使用”，不要猜测安装位置。

Windows PowerShell 可用以下方式计算目录大小：

```powershell
$bytes = (Get-ChildItem -LiteralPath $path -Recurse -File -ErrorAction SilentlyContinue |
  Measure-Object -Property Length -Sum).Sum
```

业务提醒：最小集群规格不保证目标区域可用，部署前应查阅 Oracle 的区域硬件规格页面；导入模型的计费和最低使用规则也应以 Oracle 当前官方文档为准，不要把旧版说明当作永久事实。

## 清理

只有用户明确要求清理时才删除安装产物。只删除本次运行实际创建且确认属于本技能的文件；不要删除整个用户级 bin、共享缓存或不属于本次任务的目录。项目模式下可清理本项目内的 `.tools`、`.python-packages` 和本次专用缓存；全局模式下优先保留共享 uv 与缓存。

## 故障排查

- 找不到 Python/uv：先检查当前 Codex bundled runtime 暴露的实际路径，不要只搜索旧路径。
- 发现 0 个子页面：保存并检查主页响应，确认不是网络错误页、代理页或 Oracle 页面结构变化。
- 解析 0 条记录：检查表头名称和 HTML 表格结构，不要凭记忆补数据。
- 出现未知 Capability：保留「其他」，记录原始 Capability，并更新 `CAPABILITY_TYPE` 后重新验证。
- 出现 PARTIAL_SUCCESS：查看失败 URL 和错误信息；不要将部分结果当作完整结果。
- Excel 字段为空或重复：检查页面结构变化和表格列映射。

