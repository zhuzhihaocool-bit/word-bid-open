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

本地工具免费。提取结果可交给云端判定 MCP，每次 `tools/call` 扣 `0.01`。

对应云端服务：

- `consistency-judge`
- `perf-selector`
- `personnel-threshold`
- `p2p-response-judge`
- `submission-channel-judge`

## 说明

- 不读取服务器环境。
- 不向云端自动上传文件。
- 人员工具只输出计数和交集，不输出姓名、身份证号或社保明细。
- 当前 PDF/DOCX 解析是本地 CPU 工作，服务器不承担。
