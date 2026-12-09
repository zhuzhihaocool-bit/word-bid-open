# 标题层级、段落标记高亮与证书排版（2026-12 沉淀）

本篇记录三个"看代码都对、导 PDF 才发现不对"的隐性坑。都来自某省级电网公司某批次包1 实操（2026-11-20 ~ 11-23，188 页技术文件）。

---

## 一、标题层级：段落级 outlineLvl 会被 pStyle 自带的覆盖

### 症状

反复给段落加 `w:outlineLvl`，Word 导航窗格和目录里层级**纹丝不动**。用户会说"还是和上一级平齐"。

### 根因

`w:pStyle` 指向的样式定义里**自带** `<w:outlineLvl w:val="N"/>`。段落级手写 outlineLvl 的优先级低于样式定义（样式里的属性是"直接格式"的基底，Word 以样式为准合并）。

实测本项目：

| 样式 | name | 自带 outlineLvl | 实际层级 |
|---|---|---|---|
| `heading 1`（内置） | heading 1 | 0 | 第 1 级 |
| `heading 2`（内置） | heading 2 | **1** | **第 2 级** |
| `afd` | 业绩项目名称 | 2 | 第 3 级 |
| `afe` | 业绩证明材料 | 3 | 第 4 级 |
| `aff` | 业绩证明子项 | 4 | 第 5 级 |

**最容易误判的一点**：本项目正文"1.技术偏差表""2.项目团队情况"这些章标题用的是 `outlineLvl=1`（第 2 级），**不是** `outlineLvl=0`。所以想让业绩项低于章一级，必须给 lvl=2，而不是"比章小一级就行"。

### 正解：新建自定义样式，让样式本身携带正确 outlineLvl

```python
import docx
from lxml import etree
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def ensure_outline_style(doc, style_id, name, lvl, size_half_pt, bold=True, indent_twips=0):
    """新建/覆盖一个带 outlineLvl 的段落样式"""
    styles = doc.styles.element
    for st in styles.findall(W + 'style'):
        if st.get(W + 'styleId') == style_id:
            styles.remove(st)
            break
    st = etree.SubElement(styles, W + 'style')
    st.set(W + 'type', 'paragraph')
    st.set(W + 'styleId', style_id)
    etree.SubElement(st, W + 'name').set(W + 'val', name)
    etree.SubElement(st, W + 'basedOn').set(W + 'val', 'a')      # 基于正文
    etree.SubElement(st, W + 'next').set(W + 'val', 'a')
    etree.SubElement(st, W + 'qFormat')

    ppr = etree.SubElement(st, W + 'pPr')
    etree.SubElement(ppr, W + 'keepNext')
    sp = etree.SubElement(ppr, W + 'spacing')
    sp.set(W + 'before', '240'); sp.set(W + 'after', '120')
    sp.set(W + 'line', '340'); sp.set(W + 'lineRule', 'auto')
    ind = etree.SubElement(ppr, W + 'ind')
    ind.set(W + 'left', str(indent_twips)); ind.set(W + 'firstLine', '0')
    etree.SubElement(ppr, W + 'outlineLvl').set(W + 'val', str(lvl))

    rpr = etree.SubElement(st, W + 'rPr')
    rf = etree.SubElement(rpr, W + 'rFonts')
    for k in ('ascii', 'eastAsia', 'hAnsi'):
        rf.set(W + k, '宋体')
    if bold:
        etree.SubElement(rpr, W + 'b')
        etree.SubElement(rpr, W + 'bCs')
    etree.SubElement(rpr, W + 'sz').set(W + 'val', str(size_half_pt))
    etree.SubElement(rpr, W + 'szCs').set(W + 'val', str(size_half_pt))
```

然后段落只设 `pStyle`，**不要再手写 outlineLvl**。

### 复核方式

Word 刷域后会**重写 styleId**（本项目 `PERF1/PERF2` 被改成 `afd/afe`）。所以复核**不能按原 styleId 查**，要按 `<w:name>` 或直接查 outlineLvl：

```python
import re, zipfile
z = zipfile.ZipFile(docx_path)
s = z.read('word/styles.xml').decode()
for m in re.finditer(r'<w:style [^>]*w:styleId="(\w+)"[^>]*>.*?</w:style>', s, re.S):
    x = m.group(0)
    nm = re.search(r'<w:name w:val="([^"]+)"', x)
    lv = re.search(r'<w:outlineLvl w:val="(\d+)"', x)
    if nm and '业绩' in nm.group(1):
        print(m.group(1), nm.group(1), lv.group(1) if lv else '无')
```

### 与目录的联动

`TOC \o "1-2"` 只收 outlineLvl 0–1 的标题。要让"业绩项不进目录、正文分三级"，就用：

- 章 `outlineLvl=1`（TOC 收录）
- 业绩项 `outlineLvl=2`（TOC 不收录，导航窗格可见第 3 级）

**不要**为了让层级"看起来对"而改 TOC 的 `\o` 范围——`\o "1-3"` 会把 11 个业绩项全塞进目录。

---

## 二、段落标记高亮：清 run 级高亮后，自动编号仍是黄底

### 症状

用 `run.font.highlight_color = None` 清完全文高亮，PDF 里**自动编号"1."仍是黄底**，而正文文字已变白底。

### 根因

高亮存在**两个位置**：

| 位置 | 影响范围 |
|---|---|
| `w:r/w:rPr/w:highlight` | 该 run 的文字 |
| **`w:p/w:pPr/w:rPr/w:highlight`** | **该段的段落标记，即自动编号符号** |

自动编号（`numPr`）的编号字符不在任何 run 里，它取的是**段落标记的 rPr**。所以只清 run 级，编号底色依旧。

### 正解：两处都清

```python
import docx
from lxml import etree
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def clear_all_highlight(doc):
    n = 0
    # 1) 正文段落：run 级 + 段落标记级
    for p in doc.element.body.findall(W + 'p'):
        ppr = p.find(W + 'pPr')
        if ppr is not None:
            rpr = ppr.find(W + 'rPr')
            if rpr is not None:
                for hl in rpr.findall(W + 'highlight'):
                    rpr.remove(hl); n += 1
        for r in p.findall(W + 'r'):
            rpr = r.find(W + 'rPr')
            if rpr is not None:
                for hl in rpr.findall(W + 'highlight'):
                    rpr.remove(hl); n += 1
    # 2) 表格单元格内的段落（同样两处）
    for tb in doc.tables:
        for row in tb.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    ppr = p._p.find(W + 'pPr')
                    if ppr is not None:
                        rpr = ppr.find(W + 'rPr')
                        if rpr is not None:
                            for hl in rpr.findall(W + 'highlight'):
                                rpr.remove(hl); n += 1
                    for r in p.runs:
                        if r.font.highlight_color:
                            r.font.highlight_color = None; n += 1
    return n
```

### 复核：必须两处都扫

```python
left = 0
for p in doc.element.body.findall(W + 'p'):
    ppr = p.find(W + 'pPr')
    if ppr is not None:
        rpr = ppr.find(W + 'rPr')
        if rpr is not None: left += len(rpr.findall(W + 'highlight'))
    for r in p.findall(W + 'r'):
        rpr = r.find(W + 'rPr')
        if rpr is not None: left += len(rpr.findall(W + 'highlight'))
print('剩余高亮', left)   # 必须为 0
```

### 相关：样式和 numbering.xml 里查不到高亮是正常的

如果 `styles.xml` 和 `numbering.xml` 里 `grep highlight` 都是 0，但 PDF 仍有黄底，**不要怀疑渲染**——直接查 `pPr/rPr/highlight`。本轮就是在这里卡了两轮。

---

## 三、证书排版：一份证明文件一页的尺寸天花板

### 用户口径的两种极端（都出现过，别自己拍）

| 口径 | 效果 | 页数 |
|---|---|---|
| 一图一页、整页宽 | 清晰，每份证书独立成页 | 多（19 张证书 → 约 19 页） |
| 两图一页、缩到 11.5cm | 省页，但"文字与证明文件之间空了太多"被打回 | 少（省 12 页） |

**默认按"一份证明文件一页"**。用户说"空了太多"时不要直接压成两图一页——先问是不是要"一图一页"，因为标书评审习惯是每份证件独立成页便于翻阅。

### 尺寸由原图比例决定，不是想放多大放多大

可用版心：**15.92 × 24.62cm**（A4，上下左右边距 2.54cm）。

| 证书类型 | 原图比例 h/w | 显示尺寸（宽顶格） |
|---|---|---|
| 职称证 / 房估证 / 学历证（横版） | 0.70–0.74 | **15.5 × 10.9–11.4cm** |
| 社保缴费明细表（略方） | 1.07 | **15.5 × 16.7cm** |
| 资产评估师登记卡（A4 竖版） | 1.41 | **13.8 × 19.5cm**（高度顶格） |
| 协会查询截图（16:10 横版） | 0.625 | 15.5 × 9.7cm |

**横版证书按 15.5cm 宽已是极限**，页面下半必然留白。强行拉到 20cm 高 → 宽度变 28cm 超出版心。想"填满页面"只有转横向节一条路（会打乱页码体系，慎用）。

### 分页属性的正确组合

```
[标题段]  ② 资格证明材料        ← 不加 pageBreakBefore，靠自然流动
[说明段]  …扫描件如下（共N项）：  ← keepNext
[首图]    第 1 张证书            ← 不加 pageBreakBefore（与标题说明同页）
[图注]
[第2图]   第 2 张证书            ← 加 pageBreakBefore（独占一页）
[图注]
```

**踩过的错**：给标题加 `pageBreakBefore`、首图也加 → 标题单独占一页、图被甩到下一页（图明明放得下也不回来）。正确做法是**标题不加分页，只给第 2 张起的图加**。

### 身份证正反面

正反面**同一页**（视为同一份证明文件）。两张各缩到高 8cm，正好一页放下。

---

## 四、一句话清单

- 改标题层级 → 先查 `styles.xml` 里目标样式的 outlineLvl，别只改段落
- 清高亮 → `run/rPr` 和 `pPr/rPr` **两处都要清**，自动编号看后者
- 证书排版 → 默认一图一页；尺寸由原图比例决定，横版 15.5cm 宽就是上限
- 三件事都**必须导 PDF 目视验收**，XML 层看起来"都设对了"不代表渲染对
