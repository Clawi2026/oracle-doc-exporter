# oracle-doc-exporter

Codex Skill：一句话抓取 Oracle OCI「兼容导入模型」官方文档（主页面 + 15 个厂商子页面），整理为六层结构 Excel（类型 / 模型类别 / 模型家族 / Hugging Face Model ID / Model Capability / 最低集群规格）。

## 一键安装

```bash
git clone https://github.com/Clawi2026/oracle-doc-exporter ~/.codex/skills/oracle-doc-exporter
```

Windows (PowerShell)：

```powershell
git clone https://github.com/Clawi2026/oracle-doc-exporter $env:USERPROFILE\.codex\skills\oracle-doc-exporter
```

安装后重启 Codex（或输入 `$` 查看技能列表；旧版 Codex 为 `/skills`），确认 `oracle-doc-exporter` 已加载。**目录名必须是 `oracle-doc-exporter`**（与 Skill 名一致）。

**无需手动安装任何依赖。** 首次运行时自动完成：优先复用已有工具（含 Codex 自带但不在 PATH 中的 uv/Python）→ 缺失则自动安装 uv（curl 直下二进制 → 官方脚本 → winget 逐级兜底）→ 仍失败降级标准 pip（含清华镜像）。

## 使用

在希望保存 Excel 的目录下启动 Codex，发送（推荐指令）：

```
oracle-doc-exporter 访问 https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm ，把所有兼容导入模型按六层结构整理成 Excel 导出
```

首次运行会交互式确认你的 Codex 权限模式（Settings → General → Permissions → Full access）：

- **Full access 开启** → 全局模式：工具装到用户目录、依赖全局缓存复用
- **Full access 关闭** → 项目目录模式：请先创建项目目录并完成 Codex 授权，所有安装与缓存（`.uv-cache`）都限制在项目内，导出完成后可选择清理

导出结束后会询问是否清理安装产物（只测试一次可全清，经常使用建议保留缓存）。

详细说明见 [docs/OCI兼容导入模型导出Skill快速上手指南.docx](docs/OCI兼容导入模型导出Skill快速上手指南.docx)。

## 仓库结构

```
oracle-doc-exporter/
├── SKILL.md                        # Skill 指令（权限模式分支 + 工具自查找 + 依赖降级链）
├── README.md                       # 本文件（安装/使用入口）
├── docs/
│   └── OCI兼容导入模型导出Skill快速上手指南.docx
└── scripts/
    └── export_oracle_models.py     # 确定性抓取导出脚本
```

## 更新

维护者更新本仓库后，在技能目录执行 `git pull` 再重启 Codex 即可：

```bash
cd ~/.codex/skills/oracle-doc-exporter && git pull
```
