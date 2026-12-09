# TOC 域吞噬内容 + 签名位留空规范

> 来源：2026-11-09 / 11-12 某国企单位标书（497→503 页），两轮踩坑定型。
> 前两类坑属"点更新目录就出事"，第三类属"交付前必做的人签位处理"。

---

## 一、最隐蔽的坑：表格落在 TOC 域内部，更新目录必被清空

### 症状

文档里手工插了一张表（如"评分因素及评标标准页码检索表"），排版正常、页码也对。
但**只要在 Word 里点"更新目录"或按 F9，这张表整块消失**，表格数量少 1、页码域变空。

更迷惑的是：表格位置看着在目录**下面**，长得像目录之外的内容。

### 根因

Word 的 TOC 是一个 `fldChar` 域，结构为：

```
run(fldChar begin) + run(instrText "TOC \o ...") + run(fldChar separate)
  ... 目录条目（每条是独立的 PAGEREF 域，begin/separate/end 各自闭合）
  ... 【你手工插的表格如果在这里，就属于域"结果区"】
run(fldChar end)
```

**关键判据：目录条目本身的 PAGEREF 域是嵌套的、各自闭合的，不能用"fldChar 深度归零"来定位 TOC 结束**。
必须从 `instrText` 含 `TOC` 的那一段开始，单独追踪 TOC 自己的 begin/end 配对。

```python
# 正确做法：从 TOC instrText 段开始追深度
toc_instr_i = None
for i, c in enumerate(kids):
    for it in c.iter(qn('w:instrText')):
        if 'TOC' in (it.text or ''):
            toc_instr_i = i; break
    if toc_instr_i is not None: break

depth = 0; started = False; toc_end_i = None
for i in range(toc_instr_i, len(kids)):
    for fc in kids[i].iter(qn('w:fldChar')):
        t = fc.get(qn('w:fldCharType'))
        if t == 'begin':
            depth += 1; started = True
        elif t == 'end':
            depth -= 1
            if started and depth <= 0:
                toc_end_i = i; break
    if toc_end_i is not None: break
```

### 修复：把域结束符往前挪

不要"把表格搬到别处"，那样会破坏版面。正确做法是**把那个纯 `w:fldChar end` 所在段落，前移到目录最后一条之后**：

```python
end_par = kids[toc_end_i]      # 纯 end 段（通常只有一个 run）
last_toc = kids[last_item_i]   # 目录最后一条（如"附件9 ..."）
body.remove(end_par)
last_toc.addnext(end_par)
```

改完域在目录末条闭合，表格落在域外，**更新目录不再影响它**。

### 验证（必须做）

改后执行两轮：`TOC.Update()` → `Fields.Update()`，每轮后 `Repaginate()` 并读 `d.Tables.Count`。
**表格数必须恒定**（本项目恒为 44）。若变少，说明还有内容在域内。

### 反例警告

交付后若有人手工把表格**剪切到目录上方**，会重新落入域内（域 begin 在目录标题前）。
改结构后务必重跑上面的验证。

---

## 一之二、刷目录后多出一张空白页（2026-11-27 某项目农商行实测）

### 症状

每次 `TOC.Update()` 之后，**目录最后一项与正文第一章之间多出整页空白**。删掉后一刷又回来。

### 根因

Word 刷域时会**在 TOC 域末尾自动生成一个空段落**（承载 `fldChar end`）。
该空段紧跟在目录末条之后，与"目录节的分节段落"一起被顶到下一页 → 形成整页空白。

**关键**：这不是排版问题，**调字号/行距/段前距一律无效**——Word 每次刷域都会按自己的模板重建那个空段，把手工优化全部重置。曾在这一点上反复试了多轮压缩参数，都不解决。

### 正确解法：把空段的 run 并入分节段，再删除空段

```python
# 定位：目录末条之后的那一个"只有 fldChar end、无文字"的段落
# 定位：它后面紧跟的分节段落（含 sectPr）
tail_p  = ...   # TOC 域末尾空段
sect_p  = ...   # 分节段（pPr/rPr 内含 sectPr）
# 把 tail_p 里的 run（务必含 fldChar end）整体搬到 sect_p 末尾
for r in list(tail_p.findall(qn('w:r'))):
    sect_p.append(r)
# 搬完再删空壳，避免域被截断（fldChar end 丢了目录会报错/不刷新）
tail_p.getparent().remove(tail_p)
```

**顺序不能反**：先搬 run 再删段。反过来会把 `fldChar end` 一起删掉，域变成未闭合。

### 验证

刷域两轮 → 导 PDF → 用 `pagination-and-fields.md` 的三步法判空白页（**文本空 且 图 0**，只看文本会误判扫描件页）。
两轮都要验：第一轮修好、第二轮又长出空段的情况出现过。

### 配套：目录条目格式统一（同一批改）

刷域后目录常出现"一级条目有右制表位、二级没有"导致点线右端不齐，以及字体被混成仿宋_GB2312 的情况。统一口径（实测 27 条仍收在一页、不产生空白页）：

| 项 | 值 |
|---|---|
| 字体 | 宋体 小四 |
| 一级条目 | 顶格、加粗、段前 4pt |
| 二级条目 | 首行缩进 0.85cm |
| 右对齐点线制表位 | 16cm（**每级都要加**，不能只加一级） |
| 行距 | 固定值 17pt |

---

## 二、索引表页码必须用 PAGEREF，不能用 REF

### 症状

插入 `REF bm_x \h`，更新后显示的是**书签所在段落的文字**（比如"十三、信用信息查询记录"），而不是页码。

### 原因

| 域 | 显示什么 |
|---|---|
| `REF bookmark \h` | 书签**文字内容**（`\h` 只是加超链接） |
| `PAGEREF bookmark \h` | 书签所在**页码** |

### 正确写法

```
▸ 投标响应：见 附件9「三（二）营业执照副本与执业资格证书」（第 {PAGEREF bm_f4_1 \h} 页）
```

且书签必须插在**正文标题**上（不能插在目录条目上，否则页码指向目录页）。

---

## 二之二、「页码全错」的真因是书签打错位置，不是数字填错（2026-12 和平区城发实测）

### 症状

评分索引表里 14 项页码全挤在 69/70/72 三个值上，而实际章节在 75 / 242 / 297–416 页。
第一反应是"表格填错了"，准备手工改数字。

### 先看一眼格子里装的是什么

```python
# 取索引表末列的 XML 文本
print(re.sub(r'<[^>]+>', '', cell_xml))
# 输出：PAGEREF bk30 \h 70   ← 是域，不是数字
```

**装的是 `PAGEREF` 域**：`PAGEREF` 是指令，`70` 只是上一次更新时的"域缓存结果"。
手工把 70 改成 75 只改了缓存 —— 谁在 Word 里按一次 F9 / 更新目录，立刻变回 70。

### 真因（三类，按出现频率）

| # | 真因 | 判据 | 典型表现 |
|---|---|---|---|
| ① | **书签打在了别的位置** | 域目标书签的锚点文字与该行主题无关 | 业绩三项指向 `bk30`，而 `bk30` 锚在"8.不动产登记代理机构登记证书"上 |
| ② | **多个不同评分项共用一个书签** | 同一 bookmark 被 N 行引用 | 主观分 7 项全指 `bk33`（锚在"附件九"），更新后 7 行永远同一个页码 |
| ③ | **本该是域的格子是死数字** | 格子无 `w:fldChar`，只有纯数字 | 12 项里 11 项是域、1 项是手打"49"，删页后只有它不跟随 |

### 诊断：先跑 `ref_audit`，别猜

```bash
python scripts/ref_audit.py --doc 标书.docx
# 或 MCP：word-bid:ref_audit(doc=...)
```

输出「书签清单（含锚点文字）」+「每个域：所在表/行 → 目标书签 / 显示值 / 锚点文字」+ 四类判定
`MISS / SHARED / SUSPECT / STATIC`。**看"锚点"那列就能一眼认出错位**。

### 修法（真因层，不是改数字）

1. 给每个**独立主题**补自己的书签（打在正文标题段落的 `pPr` 之后，`</w:p>` 之前）
2. 把域的 `instrText` 里 `PAGEREF bk旧` 改成 `PAGEREF bk新`
3. **同时**把域缓存结果改成当前实测页码（这样"不刷域"也是对的，"刷域"也对，双保险）
4. 两轮刷域：`Fields.Update()` + `TOC.Update()` + `Repaginate()` ×2

```xml
<!-- 域的标准结构，改指向改 instrText，改显示值改中间的 w:t -->
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText xml:space="preserve"> PAGEREF bk30 \h </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>70</w:t></w:r>          <!-- 域缓存结果，改这里 -->
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

### 什么时候共用一个书签是**对的**

三项业绩全指"（一）服务业绩表"、三项人员全指"（二）项目团队人员"—— 这几项本来就在同一节，
共用一个书签合理，评委翻一页就能往下看。`ref_audit` 也把 SHARED 只当"需确认"，不是硬错。

**真正的错是**：把"主观分 7 项"（分别在不同章节、跨 120 页）共用一个书签。

### 验收：分清"显示页码"和"物理页序"

```python
doc.Bookmarks.Item(bm).Range.Information(1)   # 显示页码（页脚印的那个）← 首选
doc.Bookmarks.Item(bm).Range.Information(3)   # 物理页序（封面/目录也算一页）
```

常量别记反：`1=wdActiveEndAdjustedPageNumber`（按页码设置调整后的**显示页码**）、
`3=wdActiveEndPageNumber`（文档**绝对页序**）。

封面与目录通常不编页码（本项目 2 页），所以 **显示页码 = 物理页序 − 2**。
Word 目录与 `PAGEREF` 显示的永远是**显示页码**，所以：

| 量 | 本项目实测 |
|---|---|
| `Information(1)` | 75 ← 应与目录条目显示值**完全相等** |
| `Information(3)` | 77 |
| 差值 | 2（= 封面 + 目录页数） |

**验收判据**：目录/索引表显示值 == `Information(1)`。两者不等 → 域是旧的，刷域。
若用 `Information(3)` 比对，必须减去封面目录页数，且这个差值**逐项目不同**（换项目就变），
禁止按固定值换算。

---

## 三、签名位留空规范（法人/被授权人签字栏）

> 需求原话："所有的法人或被授权人签名的地方，用下划线空出来，不要写上具体内容"

### 3.1 哪些算"签名位"，哪些不算

| 类型 | 处理 | 例 |
|---|---|---|
| 签名栏标签后 | **留空 + 下划线** | 「投标人代表签字：」「法定代表人签字、盖章：」「法定代表人或授权代表（签字）：」 |
| 已打印的姓名 | **删掉，改为下划线** | 「投标人代表签字：张三」→「投标人代表签字：＿＿＿」 |
| 授权书正文填空条款 | **保留** | 「我＿＿系＿＿的法定代表人，现授权委托＿＿」——这是招标文件原文格式，不是签名位 |
| 单位名称（盖章） | **保留公司全称** | 「投标人名称（公章）：某某评估…」只盖章不签名 |
| 登记表"签字"空单元格 | **不动** | 本来就是空的 |

### 3.2 实现：用 Word 原生下划线属性，不要打全角下划线字符

```python
def mk_ul_blank(n=10):
    """带 single 下划线的全角空格串，约 n 字符宽"""
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    rf.set(qn('w:ascii'), '宋体'); rf.set(qn('w:hAnsi'), '宋体'); rf.set(qn('w:eastAsia'), '宋体')
    rPr.append(rf)
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '21'); rPr.append(sz)      # 10.5pt
    u = OxmlElement('w:u'); u.set(qn('w:val'), 'single'); rPr.append(u)
    r.append(rPr)
    t = OxmlElement('w:t'); t.set(qn('xml:space'), 'preserve')
    t.text = '\u3000' * n     # 全角空格
    r.append(t)
    return r
```

**为什么不打 `＿＿＿＿＿`**：全角下划线字符打印出来线条偏粗、且与正文基线不齐；
原生 `w:u` 与字体下划线同步，打印更像正式表格。

**宽度**：10 个全角空格 ≈ 10 字符宽，手写签名够用。

### 3.3 识别规则（正则）

```python
m = re.match(r'^(.*?(?:签字|签名|名章)[^\s：:]*)\s*[：:]\s*(.*)$', text)
if not m: continue
label, tail = m.group(1).strip(), m.group(2).strip()
# 只处理签名类标签，排除"单位（盖章）"这类跟单位名的
if '代表签字' not in label and '法定代表人' not in label: continue
```

### 3.4 处理方式：清空原 run，只留标签 + 追加下划线 run

```python
keep = p.runs[0]
keep.text = label + '：'
for r in p.runs[1:]:
    r._element.getparent().remove(r._element)
p._p.append(mk_ul_blank(10))
```

### 3.5 检查清单

- [ ] 所有 `(签字|签名|名章)\s*[：:]` 段落都有下划线 run
- [ ] 没有残留 `(签字|签名)\s*[：:]\s*\S+`（冒号后还有实字）
- [ ] 授权书正文填空条款**未被误改**
- [ ] 「单位（盖章）：公司全称」保留
- [ ] 打印后能容纳手写签名（宽度 ≥ 8 字符）

---

## 四、python-docx 操作长文档的两个必备纪律

### 4.1 `Paragraph` 对象每次访问都重新包装，不能按对象身份定位

```python
# 错：p in d.paragraphs 每次是新对象，list.index() 找不到
idx = list(d.paragraphs).index(target_p)   # ValueError

# 对：比较底层元素
idx = next(i for i, p in enumerate(d.paragraphs) if p._p is target_el)
```

### 4.2 找"正文里的第 N 节"要取**最后一个**匹配

目录里也有"业绩9"这样的条目，`find` 第一个匹配会把内容插进目录区。

```python
def last_para(d, prefix):
    hit = None
    for c in d.element.body.iterchildren():
        if c.tag == qn('w:p') and ptext(c).startswith(prefix):
            hit = c        # 不 break，让它跑到最后
    return hit
```

### 4.3 Word 占用文件

`cp` 报 `Device or resource busy` 时，先 `Stop-Process -Name WINWORD -Force`，再删 `~$*.docx` 锁文件。
