# oracle-doc-exporter

Codex Skill：抓取 Oracle OCI「Compatible Models for Import」官方文档，整理为 Excel。

## 当前输出结构

Excel 包含「模型明细」「汇总统计」和「OC1区域硬件」三个工作表。

「模型明细」包含六层主结构：

1. 类型
2. 模型类别
3. 模型家族
4. Hugging Face Model ID
5. Model Capability
6. Minimum Dedicated AI Cluster Unit Shape

同时保留：

- `Available in Frankfurt (OC1)`（列名不带问号）

该列中的 `-` 和可识别的否定标记转换为 `No`，可识别的对勾或乱码对勾转换为 `Yes`；「模型明细」不输出 `来源页面`。

新增「OC1区域硬件」Sheet：只保留 Realm 为 OC1 的数据，输出 `Area`、`Region` 和每种 `Hardware Family` 的独立列，以 `Yes`/`No` 表示区域是否具备对应硬件；不输出 `Realm` 和 `Model Catalog`。

默认 Excel 直接输出到项目的 `outputs\OCI_Imported_Models_汇总.xlsx`，不在项目根目录生成后再复制。

## 使用

```text
oracle-doc-exporter 访问 https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models-OC1.htm，把 OC1 兼容导入模型及区域硬件整理成 Excel
```

## 固定运行方式

本技能默认使用 Codex 提供的 **bundled Python**：

1. 调用 Codex 的 `load_workspace_dependencies` 获取 bundled Python 路径；
2. 使用该 Python 检查 `requests`、`beautifulsoup4`、`pandas`、`openpyxl`；
3. 如果依赖缺失，提示用户后直接安装到当前项目目录的 `python-packages`；
4. 设置 `PYTHONPATH` 后继续执行导出。

不搜索用户目录中的 Python，不尝试 uv、winget 或其它 Python 安装方式，也不向用户提供运行时选择。

## 可靠性行为

- 网络请求对瞬时错误和 5xx 做有限重试；
- 通过表头名称定位列，不依赖固定列顺序；
- 未知 Capability 保持为「其他」，并输出维护警告；
- 关键字段空值、重复记录和失败页面会被报告；
- 有模型子页面或区域硬件页失败时输出 `PARTIAL_SUCCESS`，不会伪装成完整 `SUCCESS`；
- 不以固定的页面数或模型数作为硬性通过条件；
- 最终汇报会列出 bundled Python 路径、项目内 `python-packages` 依赖目录及其占用空间。

## 文件结构

```text
oracle-doc-exporter/
├── SKILL.md
├── README.md
├── docs/
│   └── OCI兼容导入模型导出Skill快速上手指南.docx
└── scripts/
    └── export_oracle_models.py
```

## 维护重点

如果 Oracle 增加新的 `Model Capability`，脚本会暂时将其归为「其他」并发出警告。维护者应更新 `scripts/export_oracle_models.py` 中的 `CAPABILITY_TYPE`，然后重新运行完整校验。
