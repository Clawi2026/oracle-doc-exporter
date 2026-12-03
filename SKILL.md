---
name: oracle-doc-exporter
description: 当用户要求抓取 Oracle Cloud Generative AI「Compatible Models for Import」文档（imported-models.htm 主页及各厂商子页面），并将兼容导入模型按六层结构（类型/模型类别/模型家族/HF Model ID/Capability/最小集群规格）整理导出为 Excel 时，使用本技能。首次运行自动安装依赖：优先 uv，缺失时自动安装 uv，失败则降级标准 pip。
---

# Oracle 兼容导入模型 → Excel 导出助手

触发本技能后，严格按以下步骤执行，**不要自行改写抓取或解析逻辑**。

## 第 0 步：首次运行提示（仅当需要安装依赖时）

在执行任何安装命令之前，先向用户原样转达以下提示：

> 本 Skill 依赖第三方 Python 库，首次运行需联网自动安装。安装过程中若 Codex 弹出网络或命令权限审批窗口，请选择 Approve（允许）。依赖安装一次后即被缓存，后续运行无需重复安装；但抓取文档仍需联网访问 docs.oracle.com。

若依赖已缓存（第 1 步检测通过且无需安装），跳过本提示。

## 第 1 步：运行环境自检（严格按顺序，不得跳步）

1. 检测 uv 是否可用：

   ```bash
   uv --version
   ```

2. **uv 可用** → 直接进入第 2 步（uv 模式）。

3. **uv 不可用** → 自动安装 uv（此时需用户 Approve，安装前务必已转达第 0 步提示）：

   ```bash
   # macOS / Linux
   curl -LsSf https://astral.sh/uv/install.sh | sh
   # Windows (PowerShell)
   powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   ```

   安装成功后当前会话的 PATH 可能未刷新，**优先使用完整路径**调用：
   - macOS / Linux：`~/.local/bin/uv`
   - Windows：`%USERPROFILE%\.local\bin\uv.exe`

4. **uv 安装失败**（用户拒绝授权、网络不通、脚本报错等任一情况）→ **降级使用标准 pip**：

   ```bash
   # macOS / Linux
   python3 -m pip install --user requests beautifulsoup4 pandas openpyxl
   # Windows
   py -3 -m pip install --user requests beautifulsoup4 pandas openpyxl
   ```

5. 若 pip 也失败 → 停止执行，向用户报告具体错误与缺失项，**不要继续运行脚本**。

## 第 2 步：运行抓取导出脚本（确定性命令，禁止改写）

**uv 模式**（依赖按需注入并缓存，不污染全局环境，优先使用）：

```bash
uv run --with requests --with beautifulsoup4 --with pandas --with openpyxl \
  python ~/.codex/skills/oracle-doc-exporter/scripts/export_oracle_models.py "[用户指定的URL]" "[输出文件名.xlsx]"
```

- Windows 下脚本路径写 `%USERPROFILE%\.codex\skills\oracle-doc-exporter\scripts\export_oracle_models.py`，`python` 保持不变（uv 自带 Python 环境）。

**pip 模式**（仅当第 1 步降级到 pip 时使用）：

```bash
python3 ~/.codex/skills/oracle-doc-exporter/scripts/export_oracle_models.py "[用户指定的URL]" "[输出文件名.xlsx]"
```

- 用户未指定 URL 时，默认：`https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm`
- 用户未指定输出文件名时，默认：`OCI_Imported_Models_汇总.xlsx`
- 只允许按上述命令执行脚本本体，不得另行编写解析代码或修改输出结构。

## 第 3 步：校验结果

1. 脚本输出应以 `SUCCESS:` 结尾。正常基线：**15 个模型类别子页面、120+ 条模型记录、0 个抓取失败**（数字随 Oracle 官方更新浮动属正常）。
2. 打开 xlsx 抽查「模型明细」Sheet，确认六层字段完整无空值：
   - 第 1 层 类型（嵌入/生文/生图/音频模型，由 Capability 推导）
   - 第 2 层 模型类别（Alibaba Qwen、DeepSeek、Meta Llama 等 15 类）
   - 第 3 层 模型家族（Qwen 3.8、Qwen 3.6、MiniMax M3 等）
   - 第 4 层 Hugging Face Model ID
   - 第 5 层 Model Capability（TEXT_TO_TEXT、IMAGE_TEXT_TO_TEXT、TEXT_TO_IMAGE、EMBEDDING、TEXT_TO_SPEECH、AUDIO_TO_TEXT 等）
   - 第 6 层 Minimum Dedicated AI Cluster Unit Shape（多个以逗号分隔）
3. 若记录数为 0 或报错，按「故障排查」处理，不要凭记忆补数据。

## 第 4 步：向用户汇报

汇报：Excel 文件路径、本次使用的运行模式（uv / uv 自动安装 / pip 降级）、模型总数、各类型数量分布（生文/生图/嵌入/音频），以及两条重要提醒：

- 表中列出的最小集群规格**不保证在目标区域可用**，部署前需查阅
  `https://docs.oracle.com/en-us/iaas/Content/generative-ai/hardware-unit-shapes-by-region.htm`
- 导入模型无 744 unit-hour 最低托管承诺，最低计费时长为 1 小时。

## 故障排查

| 现象 | 处理 |
|------|------|
| 权限弹窗被误点 Deny | 告知用户重新发送指令，再次出现弹窗时选择 Approve；uv 依赖已缓存部分不会重复下载 |
| uv 安装失败 | 已按第 1 步自动降级 pip；若 pip 也失败，报告错误并停止 |
| pip 模式下 ModuleNotFoundError | 用 `python3 -m pip`（而非裸 `pip`）确保安装到同一解释器 |
| 网络超时/连接失败 | 重试 1-2 次；仍失败检查代理与 DNS（需可访问 docs.oracle.com 与 pypi.org） |
| 记录数为 0 | 用 `python3 -c "import requests;print(requests.get('<URL>',headers={'User-Agent':'Mozilla/5.0'},timeout=60).text[:800])"` 查看页面是否改版为 JS 渲染；若是，联系技能维护者获取更新版脚本 |
| 个别子页面失败 | 看脚本的 WARNING 输出，单独重跑该 URL；不影响其余数据导出 |
