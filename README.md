# oracle-doc-exporter

Codex Skill：抓取 Oracle OCI「Compatible Models for Import」官方文档，整理为 Excel。

## 当前输出结构

「模型明细」包含六层主结构：

1. 类型
2. 模型类别
3. 模型家族
4. Hugging Face Model ID
5. Model Capability
6. Minimum Dedicated AI Cluster Unit Shape

同时保留：

- `Supported for EU?`
- `来源页面`

## 使用

```text
oracle-doc-exporter 访问 https://docs.oracle.com/en-us/iaas/Content/generative-ai/imported-models.htm，把所有兼容导入模型整理成 Excel
```

首次执行会先确认安装范围：

- 全局模式：复用用户级 uv 和依赖缓存；
- 项目目录模式：安装和缓存限制在当前项目；
- 仅使用已有运行时：不安装工具。

不确定时推荐项目目录模式或仅使用已有运行时。实际权限仍以当前 Codex 的文件系统、网络和命令审批为准。

## 可靠性行为

- 网络请求对瞬时错误和 5xx 做有限重试；
- 通过表头名称定位列，不依赖固定列顺序；
- 保留 Oracle 当前的 EU 支持字段，并将可识别的对勾/乱码对勾统一转换为 `Yes`（否定标记转换为 `No`）；
- 未知 Capability 保持为「其他」，并输出维护警告；
- 关键字段空值、重复记录和失败页面会被报告；
- 有子页面失败时输出 `PARTIAL_SUCCESS`，不会伪装成完整 `SUCCESS`；
- 不以固定的页面数或模型数作为硬性通过条件；
- 最终汇报会列出实际使用或安装的工具/依赖目录及其占用空间。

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


