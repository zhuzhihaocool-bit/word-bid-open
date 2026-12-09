# 插入/删除段落后的连锁反应清单

> 2026-10-24 ~ 10-26 在 某项目编号（某土地发展中心）标书上连续踩到，整理成通用流程。
> **一句话**：在投标文件里"加一节""删一行""加两个人"，改动本身只要 2 分钟，**收拾连锁反应要 40 分钟**——不收拾就是废标点。

## 一、为什么这是高危操作

投标文件的三处结构互相咬合：

```
正文内容 ──影响──> 分页 ──决定──> 页码
   │                              │
   └──── 目录条目 ◄──引用─────────┘
   └──── 评分索引表 PAGEREF 域 ◄──┘
```

任何段落增删都可能改变分页，而**目录和评分索引表是评委最先看的两张表**。页码错 = 评委翻不到 = 直接扣印象分，甚至认定"未按格式编制"。

## 二、动手前的三条判断

### 1. 这个段落占不占页？（决定页码会不会变）
| 段落类型 | 是否占页 | 说明 |
|---|---|---|
| 目录页内的一行提示语 | **不占页** | 删了目录总页数不变，后续页码不动 |
| 空 Heading 段（无文字） | **不占页**，但**可能充当分页占位** | 见下方"★分页占位陷阱" |
| 正文段落（有文字） | 占页 | 按字数估算，跨页点可能移动 |
| 整节内容（含标题+正文） | 占页 | 通常 ±1~3 页 |
| 表格加/删行 | 可能占页 | 跨页断点会移动，尤其表格在页底时 |

### 2. 是"删行"还是"删段"？
- 删**行内文字**（如删掉一句提示）：不影响分页；
- 删**整个段落元素**（`p.getparent().remove(p)`）：可能改变分页，**必须重测**。

### 3. ★分页占位陷阱（2026-10-24 实测踩到）
本册有 4 处 Heading1 带 `w:pageBreakBefore` 正常分页，**其余靠"空标题段"或自然流分隔**。

- **事故**：删掉「标前承诺书」前那个**看似没用的空 Heading1 段**后，该标题被挤到上一页，与「中小企业声明函」落在同一页，目录页码随之从 264 变成 263（与前一文件重号）。
- **根因**：那个空标题段实际在充当分页占位。
- **修法**：给目标标题补 `w:pageBreakBefore`。
  ```python
  from docx.oxml.ns import qn
  from docx.oxml import OxmlElement
  pPr = para._p.find(qn('w:pPr'))
  pb = OxmlElement('w:pageBreakBefore')
  pPr.find(qn('w:pStyle')).addnext(pb)      # ★必须紧跟 pStyle 之后
  ```
- ⚠️ **`pageBreakBefore` 必须紧跟 `pStyle` 之后**，append 到 pPr 末尾会报 `unexpected child element`。
- **预防**：删任何"空段落"前，先看它前后两段有没有 `pageBreakBefore`——没有就假定它会引发分页，删完必查目录。

## 三、改完必跑的验证链（顺序不能颠倒）

```
① 结构比对（段落数/表数/图数/节数 应与预期变化量一致）
      ↓
② OOXML 校验：OFFICECLI_NO_AUTO_RESIDENT=1 officecli validate <docx>   → 必须 "passed"
      ↓
③ Word COM 更新域 + 更新目录 + 导 PDF
      ↓
④ 页码连续性实测（逐页页脚提取）
      ↓
⑤ 评分索引表 11 项逐页比对
      ↓
⑥ 目录全部条目逐条比对
```

### ① 结构比对脚本（确认没误删）
```python
import docx
a, b = docx.Document('old.docx'), docx.Document('new.docx')
V = '{urn:schemas-microsoft-com:vml}imagedata'
print('段落', len(a.paragraphs), '->', len(b.paragraphs))
print('表格', len(a.tables), '->', len(b.tables))
print('图片', len(a.element.body.findall('.//'+V)), '->', len(b.element.body.findall('.//'+V)))
print('节',   len(a.sections), '->', len(b.sections))
```
**判断标准**：删 1 个提示行 + 1 个空标题 = 段落应少 2；图/表/节应不变。若图数变了，说明误删了图片所在的 run。

### ③ Word COM 更新域（关键：必须更新两次）
```python
doc.Fields.Update()                       # 第一次：更新正文域
for i in range(1, doc.TablesOfContents.Count+1):
    doc.TablesOfContents(i).Update()      # 更新目录（会重建书签）
doc.Fields.Update()                       # 第二次：目录重建后再刷 PAGEREF
doc.Save()
doc.SaveAs2(pdf_path, FileFormat=17)
```
**为什么两次**：目录更新会重建书签，第一次更新时 PAGEREF 可能指向尚未重建的书签，值不准。

### ④ 页码连续性实测
```python
import pymupdf as fitz
doc = fitz.open(pdf)
bad = [i+1 for i,pg in enumerate(doc)
       if str(i+1) not in [w[4] for w in pg.get_text('words')
                           if w[1] > pg.rect.height*0.90 and w[4].strip().isdigit()]]
print('页数', doc.page_count, '页码异常', bad or '无')
```
**说明**：此处依赖"页脚显示的页码 = 页序"（从封面起连续编号的标书成立）。若封面不编页码，需按实际偏移量校正。

### ⑤ 索引表逐页比对（不能只看数字，要看到实物）
```python
for r in d.tables[0].rows[1:]:
    name, pno = r.cells[1].text.strip(), int(r.cells[3].text.strip())
    head = doc[pno-1].get_text()[:200].replace('\n',' ')
    print(pno, name, '|', head[:70])     # 人工确认该页确实是这一章的开头
```
⚠️ **不要写"名称包含"式自动匹配**——评分项名称（"投标人业绩"）与页面标题（"业绩一览表"）用词不同，自动匹配会大量误报 FAIL。**逐页打印出来人工看**最可靠。

### ⑥ 目录逐条比对
从 PDF 第 2、3 页解析 `条目名 ....... 页码`，再回查该页是否真有该标题。注意**全半角引号差异**会造成 2~3 条误报（"信用中国" vs "信用中国"），属正常。

## 四、域更新后的页码会"自己变"

改完内容后，域会自动重算，页码往往**不是你想的那个值**。实测两例：

| 操作 | 页数变化 | 索引表页码变化 |
|---|---|---|
| 删目录提示行 + 删空标题段（均不占页） | 266 → 266 | **全不变** ✅ |
| 加 2 名人员证明材料页（+2 页） | 266 → 268 | 技术方案 6 章起全部 +2 |
| 再加 1 节「现状补办方案」（+2 页）+ 矩阵表加 2 行（+1 页） | 268 → 271 | 商务三项不变，技术方案 8 章全部后移 |

**结论**：**不要手工推算页码**，一律靠域自动更新后实测。手工改 PAGEREF 缓存值只会让它下次更新时又变回去。

## 五、必须同步的"文字配套"（最容易漏）

改了结构，文字不跟着改 = 自相矛盾。**加节/加人/删段后，必须全册正则复扫**：

```python
import re
def lt(d):
    for i,x in enumerate(d.paragraphs): yield ('P%d'%i, x.text)
    for ti,t in enumerate(d.tables):
        for ri,r in enumerate(t.rows):
            for ci,c in enumerate(r.cells): yield ('T%d.%d.%d'%(ti,ri,ci), c.text)
# 数量类（用负向断言防误伤 19/29）
re.search(r'(?<!\d)9\s*[人名份]', txt)
# 序号类（加节后原序号要顺延，容易撞号）
re.match(r'^[1-9]\. ', txt)
```
**踩过的坑**：
- 加「3. 现状补办方案」后，原「3. 同步性工作」改成了 4，但**「4. 增值服务」忘了改 5**，出现两个 4；
- 批量替换「9 人→11 人」漏了 13 处，其中 6 处是**架构图说明段、保密章人数、岗位职责小标题括号**（详见 `personnel.md` 的联动清单）。

## 六、校验工具的已知误报（别被吓到，也别放过真问题）

| 报错 | 是否真问题 | 判断法 |
|---|---|---|
| `图片 0 张 < 要求 80` | **误报** | 本册图片全是 VML `w:pict`+`v:imagedata`，脚本只统计 DrawingML `a:blip`。改用 `v:imagedata` 计数核验 |
| 禁含"××" 命中 1 处 | **误报** | 若是保密章"以×××占位"的正当描述，属正常表述 |
| 禁含旧项目编号命中 | **多半是真问题** | 但负责人履历里的真实历史项目属"合理引用"，需人工定归属（建议保留项目名称、删除编号） |
| `unexpected child element` | **真问题** | OOXML schema 顺序违规，必须修（Word 能打开 ≠ 合规） |

**工具超时 ≠ 校验失败**：29MB 级文档跑 MCP `validate_doc` 易 900s 超时，改本地直调 `scripts/validate_doc.py`（4~5 分钟出结果）。

## 七、修复记录（可作为判断参照）

| 日期 | 操作 | 页数 | 索引表 | 结论 |
|---|---|---|---|---|
| 2026-10-24 | 六项文字修改（含删提示行、删空标题） | 266→266 | 不变 | 删的都是不占页的段 |
| 2026-10-26 | 加 2 人证明材料 | 266→268 | 后 8 章 +2 | 每人 1 页 |
| 2026-10-26 | 加「现状补办方案」节 + 对照表 + 矩阵表加行 | 268→271 | 商务不变、技术 +2~3 | 正常 |
| 2026-10-26 | 架构图重绘替换（同尺寸） | 不变 | 不变 | 图尺寸未变则分页不动 |
