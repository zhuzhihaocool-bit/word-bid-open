# Word Bid Open（标书工具开源集）

[English](README.md) | **简体中文**

面向投标文件编制与交付的开源本地工具集：本地工具、MCP 服务、技能包与专家 Agent 工作流。

## 定位

本仓库沉淀可复用的**本地**能力：

- 运行在用户自己电脑上的 DOCX、PDF、XLSX、OCR、图片处理工具。
- 本地 MCP 工具：把文档提取成结构化、隐私友好的 JSON。
- 完整技能包（`bid-document`、`bid-personnel`），沉淀自真实投标文件生产实践；外加若干轻量工作流技能，负责"本地提取 + 可选云端判定"的协作编排。
- 专家 Agent 工作流与提示词。
- 本地↔云端结构化数据交换的版本化 JSON Schema。
- 脱敏后的模板与示例。

## 明确不做

- 不收录客户的投标文件、证书、身份证件、发票、合同或档案数据库。
- 不收录生产环境凭证、云端部署文件、计费数据或闭源规则实现。
- 不提供服务器端 OCR、文档转换、Word COM 自动化、图片处理或模板渲染服务。
- 不做任何未经用户发起并确认的数据上传。

## 架构

```text
本地文档
  -> 本地 MCP 提取
  -> 用户确认后的结构化 JSON
  -> （可选）云端规则判定服务
  -> 结论返回给用户
```

计算重、隐私敏感的活都在本地干；云端只接收规则判定所需的最小结构化 JSON。

## 本地 MCP 工具

提取/判定数据包工具：

- `build_consistency_bundle`（一致性数据包）
- `scan_performance_inventory`（业绩盘点）
- `build_personnel_counts`（人员计数）
- `build_p2p_review_bundle`（点对点应答数据包）
- `build_submission_rule_bundle`（递交规则数据包）

独立文档/PDF 工具（见 `tools/l0-local/`）：

- `extract_pdf_pages` — 按页码范围拆分 PDF
- `check_tax_amount` — 完税证明 PDF 逐项求和并与合计互校
- 其余 22 个：PDF 提取/清洗/合并、docx 校验、证书 OCR 串人核验、表格版面治理、分页实测等

云端判定服务（可选）为轻量 JSON 判定示例：

- 一致性判定
- 业绩组合优选
- 人员门槛判定
- 点对点应答审查
- 递交渠道与包校验

## 仓库结构

```text
local-mcp/             本地 MCP 服务与打包
tools/l0-local/        本地采集与提取工具（24 个脚本）
tools/l2-rendering/    本地交付与渲染工具（16 个脚本）
tools/shared/          共享工具
skills/                技能包
  bid-document/          完整投标文件编制技能（文档 + 脚本 + 模板）
  bid-personnel/         完整人员资质筛查技能
  <workflow>/            轻量工作流技能（一致性、人员、……）
agents/                专家 Agent 工作流与提示词
schemas/               版本化 JSON 契约
examples/sanitized/    完全匿名化示例
examples/client-configs/ 客户端配置示例
templates/sanitized/   脱敏后可再分发的模板
tests/                 单元与集成测试
docs/                  架构与贡献文档
```

## 公司身份配置

生成投标人落款文件（封套、往来函、递交包）的脚本，统一从
`skills/bid-document/assets/company.json` 读取公司身份信息。
仓库内提交的文件**只有占位值**（`某某评估…`，电话/税号/账号均为掩码）。
请在本地把每个字段替换为贵司真实信息——并永远不要把真实值提交到仓库。

## 安全规则

- 永远不要提交真实的客户或本公司文件。
- 永远不要提交凭证、API Key、令牌、身份信息或内网地址。
- 把 DOCX/PDF 文件、宏、内嵌对象、外链一律视为不可信输入。
- 不要静默上传原始文档或提取出的个人信息。
- 新增示例必须是合成数据或不可逆脱敏数据。

## 许可证

Apache License 2.0，详见 [LICENSE](LICENSE) 与 [NOTICE](NOTICE)。
