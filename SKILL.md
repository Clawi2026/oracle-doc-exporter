---
name: oracle-doc-exporter
description: 当用户要求抓取 Oracle Cloud Generative AI「Compatible Models for Import」文档（imported-models.htm 主页及各厂商子页面），并将兼容导入模型按六层结构（类型/模型类别/模型家族/HF Model ID/Capability/最小集群规格）整理导出为 Excel 时，使用本技能。执行前先交互式确认 Codex 权限模式（Full access 开/关），自动选择全局模式或项目目录模式；优先复用已有的 uv/Python（含 Codex 自带但不在 PATH 中的工具），缺失才安装；结束后提供可选清理。
---

# Oracle 兼容导入模型 → Excel 导出助手

推荐触发指令（用户侧）：

```
oracle-doc-exporter 访问 https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm ，把所有兼容导入模型按六层结构整理成 Excel 导出
```

触发本技能后，严格按以下步骤执行，**不要自行改写抓取或解析逻辑**。

## 第 0 步：权限模式确认（交互式；必须在执行任何沙箱命令之前完成）

向用户原样转达以下问题并等待回答：

> 开始前请确认你的 Codex 权限模式（Settings → General → Permissions → Full access）：
>
> A. **Full access 已开启**（或不确定）——将采用「全局模式」：工具装到用户目录，依赖缓存全局复用；
> B. **Full access 已关闭**——请确认你已提前创建项目目录并在 Codex 中完成项目授权，且当前工作目录就是该项目目录。将采用「项目目录模式」：所有安装与缓存都限制在项目目录内，结束时可选择清理。
>
> 另：本 Skill 依赖第三方 Python 库，首次运行需联网自动安装，过程中弹出的网络/命令审批请选择 Approve（允许）。依赖安装一次后缓存，后续无需重复安装；但抓取文档仍需联网访问 docs.oracle.com。

- 用户选 A 或不确定 → 走 **第 1 步（全局模式）**
- 用户选 B → 走 **第 2 步（项目目录模式）**

**重要环境差异（仅项目目录模式）**：该模式下 `TEMP` 与 `TMP` 环境变量会被自动替换为当前工作目录（项目根）——任何引用 `$env:TEMP` 的文件都会落到项目根。因此项目目录模式下所有临时/安装文件一律使用项目内相对路径，并在完成后清理，不得依赖系统临时目录。

## 第 1 步：全局模式 —— 工具查找与安装

### 1.1 先查找，后安装（避免重复安装）

按以下顺序检测 uv，**找到任一可用即用完整路径执行，跳过安装**：

1. PATH：`uv --version`
2. 常见安装位置：
   - Windows：`%USERPROFILE%\.local\bin\uv.exe`、`%LOCALAPPDATA%\Microsoft\WinGet\Links\uv.exe`
   - macOS / Linux：`~/.local/bin/uv`
3. **Codex 自带运行时**（可能不在 PATH 中，需主动搜索）：
   - Windows：在 `%USERPROFILE%\.cache\codex-runtimes\` 和 Codex 应用目录（`C:\Program Files\WindowsApps\OpenAI.Codex_*\app\resources\`）下递归查找 `uv.exe` 与 `python.exe`（例如 `Get-ChildItem -Recurse -Filter uv.exe`）
   - macOS / Linux：在 Codex 安装目录与 `~/.cache/codex-runtimes/` 下同样搜索
   - 找到后**只用 `<完整路径> --version` 验证**（uv 看版本号即可；Python 看版本 ≥ 3.8）。**不要用 `import requests` 之类检查依赖**——找到的工具没装本 Skill 的依赖属正常，依赖由后续步骤安装
   - **纪律：Codex 自带的运行时目录（codex-runtimes）只读使用**。若使用其中的 Python，装依赖必须 `--user`（装入用户目录），绝不写入 codex-runtimes 本身
4. 同步探测 Python（`py -3 --version` → `python --version` → `python3 --version`，含上一步搜到的 python.exe）：**若找到 Python ≥ 3.8 而没有 uv，可直接走 pip 模式（见 1.3），同样无需安装任何东西**。

> **注意：第 1-2 条（PATH 与常见位置）探测无结果是正常情况**——很多机器只装了 Codex、未装任何 Python/uv。此时必须继续执行第 3 条（Codex 自带运行时搜索），不要下「未安装 Python」的终局结论，也不要向用户报告失败；只有第 1-4 条全部落空才进入安装流程（1.2）。

### 1.2 确需安装 uv 时（降级链，逐级尝试）

**Windows 首选：curl.exe 下载官方二进制包**（走系统 TLS，规避 PS 5.1 `irm` 的 .NET TLS 问题）：

```powershell
curl.exe -L -o "$env:TEMP\uv.zip" https://github.com/astral-sh/uv/releases/latest/download/uv-x86_64-pc-windows-msvc.zip
Expand-Archive -Path "$env:TEMP\uv.zip" -DestinationPath "$env:USERPROFILE\.local\bin" -Force
Remove-Item "$env:TEMP\uv.zip" -ErrorAction SilentlyContinue
# 验证（zip 根目录就是 uv.exe）:
& "$env:USERPROFILE\.local\bin\uv.exe" --version
```

**备选 A：官方安装脚本**（先启用 TLS 1.2）：

```powershell
powershell -ExecutionPolicy ByPass -c "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; irm https://astral.sh/uv/install.ps1 | iex"
```

**备选 B：winget**：

```powershell
winget install --id=astral-sh.uv -e --accept-source-agreements --accept-package-agreements
```

装完后 PATH 可能未刷新，按顺序查找：`uv --version` → `%LOCALAPPDATA%\Microsoft\WinGet\Links\uv.exe`（winget 的位置）→ `%USERPROFILE%\.local\bin\uv.exe`。都找不到 → 建议用户重启 Codex 后重发指令。

**macOS / Linux：**

```bash
curl -LsSf https://astral.sh/uv/install.sh | sh
```

安装失败 → 原样重试一次 → 仍失败进入 1.3 pip 降级。

### 1.3 pip 降级（uv 彻底不可用时）

```bash
py -3 --version   # 依次尝试 py -3 / python / python3
```

- 找到可用 Python（记为 `<PY>`）→ `<PY> -m pip install --user requests beautifulsoup4 pandas openpyxl`；网络失败换清华镜像重试一次：`<PY> -m pip install --user -i https://pypi.tuna.tsinghua.edu.cn/simple ...`
- **若报 `OSError: [WinError 5] 拒绝访问 ... AppData\Roaming\Python`**（Codex Windows 沙箱的写入根限制，`%APPDATA%` 不在可写根内——**与 Full access 开关无关，默认配置实测同样出现**）→ 改装到当前目录，并以 PYTHONPATH 方式运行（实测可行）：

  ```powershell
  $target = "$PWD\.python-packages"
  <PY> -m pip install --target $target requests beautifulsoup4 pandas openpyxl
  # 之后运行脚本前必须: $env:PYTHONPATH = $target
  ```

- 全都不存在 → 停止并报告：建议用户在普通 PowerShell（Codex 外）执行 1.2 的 curl 两条命令安装 uv，或 `winget install --id=astral-sh.uv -e`，或 python.org 安装 Python（勾选 Add to PATH），完成后重启 Codex 重发指令。

## 第 2 步：项目目录模式 —— 一切限制在项目目录内

**铁律：不向 `%USERPROFILE%`、`%LOCALAPPDATA%` 等用户级目录写入任何东西；`$env:TEMP`/`$env:TMP` 已被替换为项目根，不要使用。**

### 2.1 工具查找（同 1.1 的全部四条）

找到 PATH 中或用户目录中**已存在**的 uv/Python 时：只读使用（完整路径调用），不重复安装。仅当完全找不到时，才在项目内安装（见 2.2）。

### 2.2 项目内安装 uv（仅当无任何可用 uv 时）

```powershell
mkdir .tools -Force
curl.exe -L -o ".tools\uv.zip" https://github.com/astral-sh/uv/releases/latest/download/uv-x86_64-pc-windows-msvc.zip
Expand-Archive ".tools\uv.zip" ".tools\bin" -Force
Remove-Item ".tools\uv.zip"
# 验证:
& ".tools\bin\uv.exe" --version
```

**沙箱内下载失败时**（受限沙箱常见 Windows TLS 凭据错误，如 `SEC_E_NO_CREDENTIALS`、`接收时发生错误`）→ 向用户报告并给出可在**普通 PowerShell** 中执行的等价命令（沙箱外网络正常），让用户在项目目录下手动执行后回到 Codex 重发指令：

```powershell
cd <项目目录>
mkdir .tools -Force
curl.exe -L -o ".tools\uv.zip" https://github.com/astral-sh/uv/releases/latest/download/uv-x86_64-pc-windows-msvc.zip
Expand-Archive ".tools\uv.zip" ".tools\bin" -Force
Remove-Item ".tools\uv.zip"
```

### 2.3 运行命令（项目内缓存，含托管 Python）

```powershell
$env:UV_CACHE_DIR = "$PWD\.uv-cache"
$env:UV_PYTHON_INSTALL_DIR = "$PWD\.uv-cache\python"
& ".tools\bin\uv.exe" run --with requests --with beautifulsoup4 --with pandas --with openpyxl `
  python "<export_oracle_models.py 的路径>" "[用户指定的URL]" "[输出文件名.xlsx]"
```

- 脚本路径默认 `%USERPROFILE%\.codex\skills\oracle-doc-exporter\scripts\export_oracle_models.py`；**若项目模式无法读取该路径**，先把脚本复制进项目再执行：`Copy-Item "%USERPROFILE%\.codex\skills\oracle-doc-exporter\scripts\export_oracle_models.py" .\`
- `.uv-cache`（含依赖与托管 Python）会占用数百 MB，首次下载约 1-3 分钟；结束后按第 5 步询问用户是否清理
- **pip 分支（项目内 uv 装不上时的替代，实测可行）**：用 1.1 找到的 Python（含 Codex 自带的）装依赖到项目内，**禁止 `--user`**（写用户目录，违反铁律，且沙箱写入根限制下基本必报 WinError 5——与 Full access 开关无关）：

  ```powershell
  $target = "$PWD\.python-packages"
  & "<PY 完整路径>" -m pip install --target $target requests beautifulsoup4 pandas openpyxl
  $env:PYTHONPATH = $target
  & "<PY 完整路径>" "<export_oracle_models.py 的路径>" "[用户指定的URL]" "[输出文件名.xlsx]"
  ```

## 第 3 步：运行脚本（全局模式）

**uv 模式**：

```bash
uv run --with requests --with beautifulsoup4 --with pandas --with openpyxl \
  python ~/.codex/skills/oracle-doc-exporter/scripts/export_oracle_models.py "[用户指定的URL]" "[输出文件名.xlsx]"
```

（Windows 下脚本路径写 `%USERPROFILE%\.codex\skills\oracle-doc-exporter\scripts\export_oracle_models.py`；uv 不在 PATH 时用 1.1/1.2 找到的完整路径。）

**pip 模式**（仅 1.3 降级时）：`<PY> ~/.codex/skills/oracle-doc-exporter/scripts/export_oracle_models.py "[URL]" "[输出.xlsx]"`

- 若依赖是 `--target .python-packages` 方式安装的，运行前先执行 `$env:PYTHONPATH = "$PWD\.python-packages"`

- 用户未指定 URL 时，默认：`https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm`
- 用户未指定输出文件名时，默认：`OCI_Imported_Models_汇总.xlsx`
- 只允许按上述命令执行脚本本体，不得另行编写解析代码或修改输出结构。

## 第 4 步：校验结果

1. 脚本输出应以 `SUCCESS:` 结尾。正常基线：**15 个模型类别子页面、120+ 条模型记录、0 个抓取失败**（数字随 Oracle 官方更新浮动属正常）。
2. 打开 xlsx 抽查「模型明细」Sheet，确认六层字段完整无空值：
   - 第 1 层 类型（嵌入/生文/生图/音频模型，由 Capability 推导）
   - 第 2 层 模型类别（Alibaba Qwen、DeepSeek、Meta Llama 等 15 类）
   - 第 3 层 模型家族（Qwen 3.8、Qwen 3.6、MiniMax M3 等）
   - 第 4 层 Hugging Face Model ID
   - 第 5 层 Model Capability（TEXT_TO_TEXT、IMAGE_TEXT_TO_TEXT、TEXT_TO_IMAGE、EMBEDDING、TEXT_TO_SPEECH、AUDIO_TO_TEXT 等）
   - 第 6 层 Minimum Dedicated AI Cluster Unit Shape（多个以逗号分隔）
3. 若记录数为 0 或报错，按「故障排查」处理，不要凭记忆补数据。

## 第 5 步：汇报与清理（交互式）

**汇报**：Excel 文件路径、权限模式（全局/项目目录）、工具来源（复用已有 / 新装：curl / 脚本 / winget / Codex 自带）、运行模式（uv / pip 降级）、模型总数、各类型数量分布，以及两条业务提醒：

- 表中列出的最小集群规格**不保证在目标区域可用**，部署前需查阅
  `https://docs.oracle.com/en-us/iaas/Content/generative-ai/hardware-unit-shapes-by-region.htm`
- 导入模型无 744 unit-hour 最低托管承诺，最低计费时长为 1 小时。

**清理询问**（原样转达，按回答执行）：

> Excel 已生成。是否清理本次安装产物？
>
> A. **保留**——下次运行免安装、依赖免下载（推荐会经常使用的用户）
> B. **全部清理**——适合只测试一次的场景：
>    - 全局模式：删除 uv 本体（`~\.local\bin`）与依赖缓存（约数百 MB）
>    - 项目目录模式：删除项目内 `.tools\`、`.uv-cache\`、`.python-packages\` 及 `pip_log.txt` 等临时日志（数百 MB；注意下次运行需重新下载，约 1-3 分钟）
> C. 项目目录模式下仅清理安装包、保留 `.uv-cache`/`.python-packages`（默认已自动删除下载的 uv.zip）

按用户选择执行对应删除命令（项目目录模式只删项目内目录；全局模式删除前再次确认），并在汇报中注明释放的磁盘空间。

## 故障排查

| 现象 | 处理 |
|------|------|
| 沙箱内 curl/irm 下载失败（`SEC_E_NO_CREDENTIALS`、`接收时发生错误`、TLS 凭据错误） | 多见于 Full access 关闭的受限沙箱。先按第 0 步确认权限模式；项目目录模式下按 2.2 给出沙箱外手动安装命令；全局模式下降级链（脚本/winget）会继续兜底 |
| 权限弹窗被误点 Deny | 告知用户重新发送指令，再次弹窗时选择 Approve；已缓存的依赖不会重复下载 |
| uv 安装网络中断 | 已内置：curl.exe 直下二进制（首选）→ 官方脚本（TLS12）→ 重试 → winget 备选 |
| py 命令不存在 | 依次尝试 python / python3 及 Codex 自带运行时搜索；都没有则按 1.3 报告安装指引 |
| pip install 报 `OSError: [WinError 5]` 拒绝访问 AppData\Roaming\Python | Codex Windows 沙箱写入根限制（与 Full access 开关无关，默认配置实测也会出现）；改用 `--target $PWD\.python-packages` 装到项目目录并以 PYTHONPATH 运行（1.3/2.3 已内置，实测可行） |
| 找到 Codex 自带 Python 但 `import requests` 报 ModuleNotFoundError | 正常现象：找到解释器 ≠ 依赖已装。走 pip 模式用该 Python 安装即可（优先 `--user`，WinError 5 时 `--target`），绝不写入 codex-runtimes 目录 |
| pip 模式下 ModuleNotFoundError | 必须用 `<PY> -m pip`（而非裸 pip）保证装到同一解释器 |
| uv 已安装但 Codex 找不到 | PATH 未刷新；按 1.1/1.2 的完整路径查找（含 winget Links 目录与 Codex 自带运行时）或重启 Codex |
| 项目目录模式读不到 `~/.codex/skills` 下的脚本 | 按 2.3 先把脚本复制进项目目录再执行 |
| 网络超时/连接失败 | 重试 1-2 次；仍失败检查代理与 DNS（需可访问 docs.oracle.com 与 pypi.org） |
| 记录数为 0 | 查看页面是否改版为 JS 渲染（requests 拉取前 800 字符判断）；若是，联系技能维护者获取更新版脚本 |
| 个别子页面失败 | 看脚本的 WARNING 输出，单独重跑该 URL；不影响其余数据导出 |
