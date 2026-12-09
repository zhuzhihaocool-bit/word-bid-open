# 云端判定服务接入指南（Remote Judgment Services）

> 本地负责提取，云端负责判定。文件不出本地，上传的只是结构化 JSON。

## 免费 / 付费边界（先读这个）

**不付费完全不影响正常使用。**

- 本仓库的全部本地工具（40+ 个 L0/L2 脚本、本地提取 MCP、两个完整技能包）
  **免费开源，离线可用**，不注册、不联网、不充值都能跑完整流程。
- 云端判定服务是**可选的增值步骤**：帮你把"人工逐条核对"变成"机器按规则判定"，
  省时间、更严苛。不配置它时，工作流技能会自动降级——本地汇总数据包后
  标记高风险项，转人工复核，流程不中断、功能不缺失。
- 付费按次计费（¥0.01/次），用多少扣多少，不订阅、不强制。

本仓库的轻量工作流技能（`skills/consistency-audit` 等 5 个）内置了同一条流水线：
**本地 MCP 提取 → 你确认数据 → （可选）调用云端规则判定 → 按严重度返回结论**。
云端判定服务按次计费，本文说明如何开通并接入。

## 一、快速开始（4 步）

1. **注册账号**：访问 MCP 广场 <https://api.huishoufengting.online/mcp-square>，注册站点账号（同一账号也是模型网关账号）。
2. **创建 API Key**：登录后在「密钥管理」页创建 Key，**分组选择「投标」**（云端 MCP 只对投标分组的 Key 开放，其他分组调用返回 403）。
3. **充值**：站点余额 1 单位 = 1 元人民币。云端判定每次成功调用扣 **¥0.01**，可以先小额充值试跑。
4. **配置客户端**：把下面第二节的配置粘进你的 MCP 客户端（或直接用 curl 调 JSON-RPC，见第三节）。

## 二、服务与配置

### 服务列表（全部按次计费）

| serverKey | 工具名 | 用途 | 输入数据来自 | 输入 Schema |
|---|---|---|---|---:|
| `consistency-judge` | `judge_consistency` | 投标文件一致性判定（金额/日期/人员/证号矛盾） | 本地 `build_consistency_bundle` | [consistency-bundle](../schemas/consistency-bundle.schema.json) |
| `perf-selector` | `select_performance` | 业绩组合优选（大小业绩搭配、避重复认定） | 本地 `scan_performance_inventory` | [performance-inventory](../schemas/performance-inventory.schema.json) |
| `personnel-threshold` | `judge_personnel_threshold` | 人员证书门槛判定（三证齐全池、档位余量） | 本地 `build_personnel_counts` | [personnel-counts](../schemas/personnel-counts.schema.json) |
| `p2p-response-judge` | `judge_p2p_response` | 点对点应答偏离判定（"只写符合"≠符合） | 本地 `build_p2p_review_bundle` | [p2p-review-bundle](../schemas/p2p-review-bundle.schema.json) |
| `submission-channel-judge` | `judge_submission_channel` | 递交渠道与包校验（公告>前附表>澄清优先序） | 本地 `build_submission_rule_bundle` | [submission-rule-bundle](../schemas/submission-rule-bundle.schema.json) |
| `text-compare` | `text_compare` | 通用文本对比 | 任意两段文本 | — |

### MCP 客户端配置（Streamable HTTP）

通用格式（各客户端字段名略有差异，Claude Desktop / Cline / WorkBuddy 等均支持远程 MCP）：

```json
{
  "mcpServers": {
    "consistency-judge": {
      "type": "http",
      "url": "https://api.huishoufengting.online/mcp/consistency-judge",
      "headers": {
        "Authorization": "Bearer <YOUR_SUB2API_KEY>"
      }
    }
  }
}
```

把 `<YOUR_SUB2API_KEY>` 换成你在第二步创建的 Key（形如 `sk-...`）。
需要多个服务就复制多段，替换 `serverKey`。环境变量写法（客户端支持时更安全）：

```json
"Authorization": "Bearer ${SUB2API_KEY}"
```

## 三、直接调 JSON-RPC（curl / 脚本）

MCP over Streamable HTTP 就是标准 JSON-RPC 2.0：

```bash
BASE="https://api.huishoufengting.online/mcp"
KEY="sk-你的Key"

# 1) 握手（免费）
curl -s "$BASE/consistency-judge" \
  -H "Authorization: Bearer $KEY" \
  -H "Content-Type: application/json" \
  -H "Accept: application/json" \
  -d '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{
        "protocolVersion":"2025-03-26",
        "capabilities":{},
        "clientInfo":{"name":"curl","version":"1.0"}}}'

# 2) 列工具（免费）
curl -s "$BASE/consistency-judge" \
  -H "Authorization: Bearer $KEY" -H "Content-Type: application/json" \
  -H "Accept: application/json" \
  -d '{"jsonrpc":"2.0","id":2,"method":"tools/list"}'

# 3) 调用判定（计费 0.01/次）
curl -s "$BASE/consistency-judge" \
  -H "Authorization: Bearer $KEY" -H "Content-Type: application/json" \
  -H "Accept: application/json" \
  -d '{"jsonrpc":"2.0","id":3,"method":"tools/call","params":{
        "name":"judge_consistency",
        "arguments":{"bundle":{ ...本地提取的一致性数据... }}}}'
```

`arguments` 的结构见第二节表格里的 Schema 文件；本地工具（`local-mcp/bid_local_mcp.py`）
的输出本身就是按这些 Schema 产出的，可以直接透传。

## 四、计费规则

- `initialize` 与 `tools/list` **免费**，随便探。
- 每次**成功**的 `tools/call` 扣 ¥0.01。
- 调用失败自动退款；相同 `Idempotency-Key` 重试不会重复扣费。
- 扣费记录可在站点管理页查询。

## 五、隐私边界（服务端硬约束）

云端服务是**纯 JSON 规则引擎**：

- 只接受结构化 JSON —— 不接收 DOCX/PDF/XLSX 原文件
- 不运行 OCR、文件解析、模板渲染、任何子进程
- 本地工具在提取时已做脱敏（哈希、计数、定位符、短中性片段），
  原始文件、证件图片、社保明细、合同原件永不离开你的电脑

## 六、配合本地 MCP 使用

```text
pip install -r local-mcp/requirements.txt
python local-mcp/bid_local_mcp.py        # 启动本地提取 MCP
```

完整流水线：本地工具产出 bundle JSON → 人工确认无敏感内容 → 调云端判定 →
按返回的 findings（含严重度）逐条处置。详见 [README](../README.md) 与
`skills/` 下各工作流技能。
