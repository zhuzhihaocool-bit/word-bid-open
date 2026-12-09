# bid-local-mcp

本地 MCP 负责 DOCX/PDF 解析和结构化提取；原始文件不上传。

## 安装

```powershell
cd "<path-to-repo>\local-mcp"
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## 工具

- `build_consistency_bundle`
- `scan_performance_inventory`
- `build_personnel_counts`
- `build_p2p_review_bundle`
- `build_submission_rule_bundle`

本地工具免费。提取结果**可选**交给云端判定 MCP，每次 `tools/call` 扣 `0.01`。

对应云端服务（本地输出即云端输入）：

| 本地工具（免费） | 产出 | 云端判定（可选，0.01/次） |
|---|---|---|
| `build_consistency_bundle` | 一致性数据包 | `consistency-judge/judge_consistency` |
| `scan_performance_inventory` | 脱敏业绩清单 | `perf-selector/select_performance` |
| `build_personnel_counts` | 证书/社保交集计数 | `personnel-threshold/judge_personnel_threshold` |
| `build_p2p_review_bundle` | 点对点应答行级分类 | `p2p-response-judge/judge_p2p_response` |
| `build_submission_rule_bundle` | 递交包清单+规则摘要 | `submission-channel-judge/judge_submission_channel` |

未配置云端服务时，本地流程完整可用：产出数据包后按需人工核对即可。
接入方法见 [docs/remote-judgment.md](../docs/remote-judgment.md)。

## 说明

- 不读取服务器环境。
- 不向云端自动上传文件。
- 人员工具只输出计数和交集，不输出姓名、身份证号或社保明细。
- 当前 PDF/DOCX 解析是本地 CPU 工作，服务器不承担。
