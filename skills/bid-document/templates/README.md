# bid_builder 模板（长方案脚本化构建工具库）

**来源**：某化工集团 2027-2028 服务方案 r1→r5 五轮迭代实测打磨（2026-10-19），491 行、已修复 OOXML schema 顺序与图片缩放。

**适用**：≥2 万字的服务方案/技术方案，需要多轮修订（补章、加案例、插图、改格式）。

## 用法

```bash
# 1) 复制模板到项目目录
cp <skill>/templates/bid_builder_template.py <项目目录>/bid_builder.py

# 2) 建内容分片（每片一个 render(doc)）
#    plan_part1.py / plan_part2.py / ... 各 def render(doc): ...

# 3) 建主构建 build_plan.py
```

```python
# build_plan.py
import zipfile, shutil, re
from docx import Document
from bid_builder import init_document, add_page_number
import plan_part1, plan_part2, plan_part3, plan_part4

def build():
    doc = init_document()
    plan_part1.render(doc)
    plan_part2.render(doc)
    plan_part3.render(doc)
    plan_part4.render(doc)
    add_page_number(doc)
    doc.save('方案.docx')
```

## 已内置的关键件（不要重复造）

| 函数 | 用途 | 内含的坑修复 |
|---|---|---|
| `init_document()` | A4、页边距（2.54/2.54/2.8/2.6）、正文宋体12pt/1.5倍行距、标题黑体四级 | **H1-H4 显式关闭内置斜体**（Heading4 自带 `<w:i/>`）、`<w:i>` 按 schema 序插入、同步 `Heading N Char` |
| `h1/h2/h3/h4` | 四级标题 | keepNext、黑色、段落间距 |
| `p / li` | 正文/列表段 | 首行缩进 2 字符（`firstLineChars=200` + `firstLine=480` 双保险）、两端对齐 |
| `table()` | 通用表格 | Table Grid、表头灰底、**跨页重复表头 tblHeader**、全表行 `cantSplit` |
| `_setup_tool_table()` | 工具表（宽表） | **tblPr schema 顺序**（tblStyle→tblW→jc→tblLayout→tblCellMar→tblLook，先摘 tblLook 后回插） |
| `build_gantt_table()` | 甘特式组织实施计划表 | 窄边距、固定列宽、■ 标记、双层表头 |
| `build_balance_table()` | 进度平衡表 | 双层表头（gridSpan/vMerge） |
| `picture()` | 插图 + 图注 | **按 max_w/max_h 等比缩放**（先算比例再选约束边，避免超页）、居中、图注小字 |
| `add_page_number()` | 页脚 PAGE 域 | 首页不同 |
| `signoff()` | 落款 | 公司名 + 日期右对齐 |

## 配套：目录页码两轮构建

```
第1轮 build → Word COM 导 PDF → pymupdf 取各章起始页（页首80字符匹配，跳过封面/目录页）
     → 回填 toc_pages.json
第2轮 build（读 toc_pages.json）→ 导 PDF → 正则抽目录点线后数字逐章核验
```

**必须两轮**：内容一改页码就变；目录页码是静态文本，不靠 TOC 域刷新。

## 验证链（每轮构建后跑）

```bash
# 1) schema（必须 passed，能打开 ≠ 合规）
OFFICECLI_NO_AUTO_RESIDENT=1 officecli validate 方案.docx
# 2) 内容校验（大文档直调，MCP 会 900s 超时）
python <skill>/scripts/validate_doc.py --doc 方案.docx --checks checks.json
# 3) 结构校验
pwsh <skill>/scripts/validate-bid.ps1 -BidDoc 方案.docx -ResidualPattern "审计","旧项目名"
# 4) 页码一致性
python -c "pymupdf 抽目录页码 vs 实际章节起始页，11/11 全绿"
```

## 修订纪律

- 每轮开工前 `cp` 脚本 + docx 到 `_backup_rN/`
- 每轮记录：新 MD5、字数/页数/图数/表数增量、页码核验结果
- 用户可能手动改文档 → 判据看 **结构指标**（段落/表格/图片/汉字数）而非 MD5

---

# 声明类模板

## 非联合体投标声明_模板.md

**适用**：招标文件明确「不接受/不允许联合体投标」时（即使"投标文件制作要求"章节未列明，也必须提供——这是最高频漏件）。

**转 Word 的要点**：
- 必须载明**项目名称 + 项目编号**，不能只写"本项目"
- 必须写明「未组成联合体」「不以联合体形式投标」
- **单独成页**，不得只在投标函里一句话带过
- 加盖投标人公章 + 法定代表人或授权代表签字 + 日期

**核对口径**：缺失或要素不全 → `[❌ 不符合]`（形式审查，不设"存疑"）。判定框架见 `references/audit-methodology.md` 第九节「联合体三态判定」。
