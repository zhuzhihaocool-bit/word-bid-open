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

## 整体怎么配合用（agent + 技能 + MCP）

同一套流水线，三种用法，按任务自选：

| 用法 | 用什么 | 联网 | 适合 |
|---|---|---|---|
| **1. 人直接跑脚本** | 手动执行 `tools/` 脚本 | 不联网 | 一次性修补，手边没有 AI |
| **2. AI agent 纯本地** | agent 加载 `SKILL.md`，驱动 `local-mcp/` | 不联网 | 日常投标文件审查 |
| **3. AI agent + 云端判定** | 用法 2 + 可选判定 MCP | 可选，按次计费 | 机器级、带严重度分级的核查 |

技能负责"怎么编排"，AI agent 提供判断力，本地工具干重活，`schemas/`
是本地↔云端的契约。**用法 2 不注册任何账号即可完整工作**；用法 3 的
云端判定永远是可选项。

详见 [docs/architecture.md](docs/architecture.md) · 云端接入：
[docs/remote-judgment.md](docs/remote-judgment.md)

## 路线图

- [ ] 单文件 CLI 入口（`bidtool <子命令>`），把 L0/L2 脚本统一挂载，人和 agent 都好用
- [ ] 技能包一键安装进支持 Agent-Skills 格式的 agent 宿主
- [ ] 本地 MCP 打包分发（单文件可执行 / pip 包）
- [ ] 更多脱敏模板与合成示例
- [ ] 高风险工具（docx 精细手术、PDF 切片）的单元测试与 CI

## 云端判定服务（可选，按次计费）

`skills/` 下五个工作流技能可以把本地提取、脱敏后的结构化 JSON 包
**可选地**发给轻量云端规则服务——一致性判定、业绩组合优选、人员门槛、
点对点应答、递交渠道校验——每次成功调用约 ¥0.01。

**不付费完全不影响正常使用。** 全部本地工具离线可用；未配置云端服务时，
各工作流自动降级为人工复核模式。云端只接收受限 JSON——不收文件、不跑 OCR、
不上传原始文档。

- 接入指南（注册 → 建 Key → 充值 → 粘贴配置）：
  [docs/remote-judgment.md](docs/remote-judgment.md)
- 现成客户端配置：
  [examples/client-configs/remote-judgment.mcp.json](examples/client-configs/remote-judgment.mcp.json)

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
