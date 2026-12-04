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

安装后重启 Codex（或输入 `/skills`），确认 `oracle-doc-exporter` 已加载。

**无需手动安装任何依赖。** 首次运行时自动完成：检测 uv → 缺失则自动安装 uv → 安装失败降级标准 pip。依赖一次安装即缓存。

## 使用

在希望保存 Excel 的目录下启动 Codex，发送：

```
oracle-doc-exporter 把所有兼容导入模型按六层结构整理成 Excel 导出
```

详细说明见 [docs/OCI兼容导入模型导出Skill快速上手指南.docx](docs/OCI兼容导入模型导出Skill快速上手指南.docx)。

## 仓库结构

```
oracle-doc-exporter/
├── SKILL.md                        # Skill 指令（含依赖自动安装逻辑）
├── README.md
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
