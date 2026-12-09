# 子智能体任务派发模板

每次派发子智能体任务时，必须按以下格式填写后发送。

---

## 【子智能体名称】

| 项目 | 内容 |
|---|---|
| **工作目标** | （一句话描述最终要达成什么） |
| **工作内容** | （具体要做的事情，逐条列出） |
| **工作计划** | （步骤1/2/3...） |
| **实现方式** | （用哪些 word-bid 工具 + 哪些兜底手段，见下方标准白名单） |
| **可用工具** | （具体列出可调用的工具名） |
| **文件范围** | （可读文件列表、可写文件列表） |
| **完成标准** | （量化、可验证的标准——不仅"有内容"，还要含 validate_doc exit_code=0） |
| **产出物清单** | （完成后必须列出的所有修改/生成的文件绝对路径） |
| **通信规则** | （完成后反馈什么内容给主线程、何时反馈） |

---

## 标准工具白名单（2026-10-17 对齐 word-bid MCP 14 工具）

| 任务类型 | 首选工具 | 兜底 | 禁止 |
|---|---|---|---|
| 下划线空白填充 | word-bid:fill_blanks（先 dry_run） | skill scripts/fill_blanks.py | officecli find/replace 手搓 |
| 表格填数 | word-bid:table_fill（先 dry_run） | scripts/table_fill.py | GCP 坐标改表格 |
| 图片插入 | word-bid:insert_images（先 dry_run） | scripts/insert_images.py；docx 内嵌图先 zipfile 提取 | 直接改 XML |
| 标题/分节/页码 | word-bid:structure_setup（先 dry_run） | scripts/structure_setup.py | — |
| 结构化整册/清单生成 | word-bid:generate_doc（manifest+jinja） | — | — |
| **历史标书改版复用** | word-bid:reuse_template（--scan 先定归属 → --rules 替换验证） | scripts/reuse_template.py | 盲目全局 find/replace |
| **投标工具导入模板填写（Excel）** | word-bid:fill_import_excel（先 dry_run；文本列防科学计数；一人一文件） | scripts/fill_import_excel.py | 手搓 openpyxl 无回读 |
| 校验验收 | word-bid:validate_doc + scripts/validate-bid.ps1 双跑 | — | 只看 view text |
| 投标附件 PDF 拆分/清洗/合并 | word-bid:extract_pdf_pages / clean_pdf_text（先 dry_run 审计）/ merge_pdf | scripts/pdf_attachments.py | 手搓 pymupdf 序列无验证 |
| **业绩三件套结构核查** | word-bid:verify_performance（先 dry_run） | scripts/verify_performance_pdfs.py | 跳过结构盘点直接目检 |
| 多文件合并 | scripts/merge-docx.ps1（Word COM） | — | python-docx 合并 |
| 招标文件/PDF 读取 | opendataloader-pdf、officecli view text | — | — |
| 知识库读写 | ima-skill | scripts/list_kb.py 等 | — |

通用铁律（写进每次派发）：编辑类调用必须先 dry-run；同一文件同一轮只用一种工具；完成标准必须包含 validate_doc 通过；产出物报绝对路径；**改版复用只改身份信息四维度（项目名/批次名/编号/落款日期），评分细则与法规的原文引用保留**。

**业绩类任务附加铁律**：交付前必须跑 verify_performance（结构齐全 + 发票张数≈验票页数），并按 `references/performance-invoice-verification.md` 人工目检 ≥250dpi 确认：发票开票日期、合同签订日期均在业绩窗口内、无红冲、票号与验票一一对应。结构核查通过 ≠ 业绩合格。

---

## 示例

```
【Laplace — 附件2-1证件填充】

- 工作目标：将营业执照、资格声明函、服务承诺函等证件内容填入主投标文件附件2-1区域
- 工作内容：
  1. 核对 _certs/ 目录证书文件与附件2-1 各小节的对应关系
  2. 填写供应商资格声明函正文（下划线空白）
  3. 填写服务承诺函正文
  4. 插入营业执照、资质证书扫描件
  5. 信用记录查询截图（需用户协助）
- 工作计划：先 dry-run 全部填充/插图目标 → 逐项实跑 → 双层校验 → 反馈
- 实现方式：word-bid:fill_blanks / insert_images / table_fill（均先 dry_run）
- 可用工具：word-bid MCP（fill_blanks、insert_images、table_fill、validate_doc）、
  scripts/validate-bid.ps1、officecli（只读）、zipfile 提取内嵌图
- 文件范围：
  - 读：主投标文件_docx、_certs/ 目录、招标文件_docx
  - 写：主投标文件_docx
- 完成标准：
  - fill_blanks 报告无 FAIL；SKIP 项逐条核对确认为"已填/装饰段"
  - 图片数与计划插入数一致（validate_doc 统计）
  - word-bid:validate_doc exit_code=0（must 含公司全称与项目名，forbidden 含旧项目名）
  - 需用户提供的内容已明确标注
- 产出物清单：主投标文件_docx 的绝对路径 + validate_doc REPORT_JSON
- 通信规则：每完成一项立即反馈主线程，全部完成后汇总报告
```
