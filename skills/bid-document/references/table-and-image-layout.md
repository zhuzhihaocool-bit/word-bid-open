# 表格列宽、拆表、跳页与证件图排版（某项目编号 沉淀）

> 适用：招标文件自带的格式表格（资格审查表、人员一览表、设备表、业绩表）填空后
> 出现「单字竖排」「整块跳页留大片空白」「每页只剩一行说明」这类版面病。
> 本文给判据和代码骨架，不依赖具体项目。

---

## 一、先算版心，再谈列宽（所有列宽问题的起点）

列宽必须落在**版心**内，先取三个数：

```python
s = doc.sections[-1]
usable_cm = s.page_width.cm - s.left_margin.cm - s.right_margin.cm
usable_tw = int(usable_cm * 567)      # 1cm = 567 twips
```

A4 常规页边距（上下 3.17cm / 左右 3.17cm）下 `usable_cm ≈ 14.66`、`usable_tw ≈ 8312`。

**高频症状：原表 gridCol 合计大于版心。**
本项目设备表原始 `[840,2520,1441,1439,900,1404] = 8544 twips(15.07cm)`，超版心 0.41cm；
Word 仍能显示，但列宽一旦重排就会挤爆。**动手前先跑一次合计校验**：

```python
g = [int(c.get(qn('w:w'))) for c in tbl.find(qn('w:tblGrid')).findall(qn('w:gridCol'))]
assert sum(g) <= usable_tw + 20, 'gridCol 合计超版心，先重设'
```

---

## 二、按内容实测宽度分配（不要凭感觉拍）

估算公式（宋体 10.5pt 场景）：全文宽 ≈ `中文字数 × 字号pt + 英文数字字符数 × 字号pt × 0.5`，再 `/72×2.54` 转 cm。

预算时留三条**硬约束**（少一条就会竖排）：

| 列类型 | 内容样例 | 最小宽度 |
|---|---|---|
| 时间段 | `2025.12—2026.01` | **≥1400 twips**（约 2.5cm，可容两行折） |
| 电话/证号 | `186****7184`（11 位数字） | **≥1330 twips** |
| 单位全称 | `某某资产评估土地房地产估价有限公司`（19 字） | ≥3400 twips（6cm），否则 4 行以上 |

**腾空间的合法手段**（按优先级）：

1. **单位列写"本公司"**——表内已有项目名称与落款标明主体，全称 6.67cm 换成 1.8cm，一次腾出 4.8cm；
2. 备注列内容压缩成短语（`本科；2012-03-01取证` 而非整句）；
3. 规格型号列允许折 3–4 行，不必强求单行。

**禁止**：为了凑总宽把某一列压到 <600 twips，结果一定是单字竖排。

---

## 三、设宽度的正确写法（三处同时改，缺一无效）

`table.columns[i].width` 只改 `gridCol`，**实测不生效**。必须三处齐改：

```python
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_widths(table, widths_tw):
    tbl = table._tbl
    tblPr = tbl.tblPr
    # (1) tblLayout=fixed —— 且必须排在 tblCellMar / tblLook 之前
    for e in tblPr.findall(qn('w:tblLayout')):
        tblPr.remove(e)
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    anchor = tblPr.find(qn('w:tblCellMar')) or tblPr.find(qn('w:tblLook'))
    (anchor.addprevious(layout) if anchor is not None else tblPr.append(layout))

    # (2) gridCol
    grid = tbl.find(qn('w:tblGrid'))
    for gc, w in zip(grid.findall(qn('w:gridCol')), widths_tw):
        gc.set(qn('w:w'), str(w))

    # (3) 每个 tc 的 tcW —— 按 gridSpan 累加，否则合并单元格会错位
    for tr in tbl.findall(qn('w:tr')):
        ci = 0
        for tc in tr.findall(qn('w:tc')):
            tcPr = tc.find(qn('w:tcPr'))
            if tcPr is None:
                tcPr = OxmlElement('w:tcPr'); tc.insert(0, tcPr)
            span = 1
            gs = tcPr.find(qn('w:gridSpan'))
            if gs is not None:
                span = int(gs.get(qn('w:val')))
            for e in tcPr.findall(qn('w:tcW')):
                tcPr.remove(e)
            tcW = OxmlElement('w:tcW')
            tcW.set(qn('w:w'), str(sum(widths_tw[ci:ci + span])))
            tcW.set(qn('w:type'), 'dxa')
            tcPr.insert(0, tcW)
            ci += span
```

改完必跑 `OFFICECLI_NO_AUTO_RESIDENT=1 officecli validate <docx>`，`tblLayout` 位置错了会报
`unexpected child element 'w:tblLayout'`，而 Word/python-docx 都能正常打开——**能打开 ≠ 合规**。

---

## 四、表内多组 gridSpan 共存 → 必须拆表（本项目最大教训）

招标文件的格式表常把「基本信息 + 工作经历 + 业绩」塞进一张表，各段 `gridSpan` 语义完全不同：

| 段 | gridSpan 序列 | 语义 |
|---|---|---|
| 基本信息行 | `[2,2,2,3,2,1]` | 姓名|值|性别|值|年龄|值 |
| 证书行 | `[3,3,4,2]` | 证书标签|值|年限标签|值 |
| 工作经历行 | `[1,2,2,2,5]` | 时间|地点|单位|职务|主要工作 |

**一套列宽无法同时满足三段**：为让「时间」列够宽（第 1 列），就得压「电话」列（第 12 列，span=1），
结果电话竖排成 11 行；反过来加宽第 12 列，时间列又炸。实测迭代 6 轮仍顾此失彼。

**正解：按语义块拆成两张独立表，各设各的列宽。**

```python
import copy
from docx.oxml import OxmlElement

tbl = t._tbl
trs = tbl.findall(qn('w:tr'))
split_at = 9                      # 前 9 行留原表（基本信息+工作经历），第 9 行起搬到新表
tbl2 = copy.deepcopy(tbl)
for tr in tbl2.findall(qn('w:tr')):
    tbl2.remove(tr)
for tr in trs[split_at:]:
    tbl.remove(tr); tbl2.append(tr)
spacer = OxmlElement('w:p')       # 必须插空段，否则 Word 会把两张表合并渲染
tbl.addnext(spacer); spacer.addnext(tbl2)
```

拆完 `d.tables[9]` / `d.tables[10]` 各设列宽即可，两段互不牵制。

> 拆表会让 `doc.tables` 索引整体后移一位，**后续所有按索引取表的代码要同步改**。

---

## 五、整块跳页留大片空白：三个成因，逐个拆

症状：某页只排到 40% 高度，剩下全空，下一段内容整块跳到新页。

| 成因 | 判据 | 修法 |
|---|---|---|
| **行被锁死不拆** | 行的 `trPr` 里有 `<w:cantSplit/>` | 删除该元素 |
| **行高固定** | `trHeight` 的 `hRule` 为 `exact`/缺省 | 改 `w:hRule="atLeast"` |
| **表头与内容分离** | 表头行与首个数据行分处两页 | 表头行加 `keepNext`；正式跨页表给首行加 `<w:tblHeader/>` |

```python
def relax_rows(tbl):
    for tr in tbl.findall(qn('w:tr')):
        trPr = tr.find(qn('w:trPr'))
        if trPr is None:
            continue
        for e in trPr.findall(qn('w:cantSplit')):
            trPr.remove(e)
        for e in trPr.findall(qn('w:trHeight')):
            e.set(qn('w:hRule'), 'atLeast')
```

本项目资格审查表 16 行**全部**带 `cantSplit`，导致「近三年」整段被推下一页；清掉后正常续排。

---

## 六、证件图：缩放只有一条通道

### 6.1 手改 `wp:extent` 无效（实测两次失败）

`doc.inline_shapes[i]` 背后是 `<wp:inline><wp:extent cx cy/>`。**直接改 extent 的 cx/cy 不会改变显示尺寸**——
本项目连续两次（v1.52/v1.53）改 extent，渲染出来图片纹丝不动，页数也不变。

唯一可靠通道：

```python
s = doc.inline_shapes[0]
ratio = s.height.cm / s.width.cm
s.width = Cm(8.2)
s.height = Cm(8.2 * ratio)      # 必须同步设 height，否则变形
```

### 6.2 新建段落插图的 parent 必须是 `Document._body`

```python
from docx.text.paragraph import Paragraph

p_el = OxmlElement('w:p')
anchor.addnext(p_el)
para = Paragraph(p_el, doc._body)      # ✅ 传 doc._body
# Paragraph(p_el, anchor.getparent())  # ❌ CT_Body 没有 .part → AttributeError
para.add_run().add_picture(path, width=Cm(8.2))
```

同理，给新段落套样式不要用 `para.style = 'Heading 3'`（会因父级无 `part` 报错），
改为直接写 `pStyle`：

```python
pPr = p_el.get_or_add_pPr()
ps = OxmlElement('w:pStyle'); ps.set(qn('w:val'), style_obj.style_id)
pPr.insert(0, ps)
```

### 6.3 每人一页的尺寸预算（先算后放，别靠分页属性硬拗）

版心高 ≈ `29.7 - 上下边距 ≈ 24.6cm`。一人一页（身份证 + 土地证 + 两行说明）的实测配比：

| 元素 | 尺寸 | 占高 |
|---|---|---|
| 三级标题（人名） | 12pt 加粗 | 0.8cm |
| 身份证（正反面合成一张） | **宽 Cm(8.2)** | 9.4cm |
| 号码说明（9pt 单行） | — | 0.5cm |
| 执业证书 | **宽 Cm(12.6)** | 9.2cm |
| 证书说明（9pt 单行） | — | 0.5cm |
| **合计** | | **20.4cm** ← 余量 4cm 才安全 |

### 6.4 ★ 因果铁律：图放不下时，加 keepNext/分页只会更糟

本项目连续两版踩同一坑：

- v1.55（图 8.6cm + 13.6cm）→ 证书说明被挤到下一页，107 → **116 页**，且出现只有一行文字的废页；
- v1.56（只加 `pageBreakBefore` + `keepNext`，图不改）→ 说明继续溢出，恶化到 **122 页**，出现偶数页空白；
- v1.57（把图压到 8.2cm + 12.6cm）→ **114 页**，8 人连排零空白。

**结论：分页属性只能决定"在哪里断"，不能决定"装不装得下"。**
先按 6.3 的预算缩图，再谈 `pageBreakBefore`/`keepNext`。顺序反了必然产生废页。

---

## 七、清单页与正文人数必须联动

正文常有「服务人员1：姓名____」这类**占位清单**。加人后只改一览表、不改清单，会出现
正文写 6 人、一览表列 8 人的自相矛盾。

本项目从 6 人扩到 8 人（6 服务 + 2 备选），清单同步从 6 行扩到 8 行，并把占位补成实名：

```python
# 复制最后一个占位段，逐个 addnext，保证顺序
last = placeholders[-1]
anchor = last._p
for k in range(6, len(PEOPLE)):
    new_p = copy.deepcopy(last._p)
    anchor.addnext(new_p)
    anchor = new_p
    set_para_text(Paragraph(new_p, doc._body), '%s：姓名　%s' % PEOPLE[k])
```

**校验口径**：`doc.tables[人员表].rows-1`（人数）必须等于清单段落数，也等于证明材料页中
Heading 3 标题数。三者不等即为漏改。

---

## 八、历史标书里的「清单类内容」有两种载体，检索时都要试

找设备清单时按表格搜遍历史标书**全无命中**，最后发现清单在**正文段落**里逐行排列：

```
与委托人配合配备的设备
序号  名称      规格型号  单位 数量 国别/生产企业 备注
1     估价数据系统  开发设计  套   1    国有       信息采集
...
```

**泛化判据**：历史标书的清单可能有两种载体——①真 `<w:tbl>` 表格；②正文段落逐行文本。
按 `doc.tables` 搜不到时，**下一步必须全文检索关键词**（`grep "耗材"`、`grep "配合配备的设备"`），
不要直接判定"历史标书没有"。

本项目落地路径：`grep -n "与委托人配合配备的设备" .workbuddy/tmp/xxx_full.txt` → 读到完整 11 项清单。

---

## 九、设备表选型要挂到需求书条款上，不是照抄模板

抄历史清单只解决"有什么"，不解决"该不该有"。**每项都要能指回需求书条款**：

| 设备 | 挂哪条 | 不写的后果 |
|---|---|---|
| **项目服务车辆** | 需求书「提供相关车辆保障服务」 | 直接判未响应需求书，可能废标 |
| 移动办公终端 | 需求书「接到委托书 2 小时响应」 | 承诺无法支撑，评委质疑可实施性 |
| 估价数据系统 | 评分项「评估方法与技术路线」 | 技术分说理缺硬件支撑 |

反向也要注意：**20 年前的装订机/传真机/固定电话**在 2026 年的标书里属于冗余项，占行位不占分，
该删就删（本项目 11 项砍到 6 项，腾出的行位给了车辆和移动终端）。

购入时间只要求**早于投标截止日、处于正常折旧期**，不必与发票严格对应；
但若评委追问归属证明，需能提供固定资产清单——**数量不要虚高到拿不出实物**。

---

## 十、收尾检查清单

- [ ] gridCol 合计 ≤ 版心 twips
- [ ] 每个 `<w:tc>` 的 tcW 都按 gridSpan 重算过
- [ ] `tblLayout` 在 `tblCellMar`/`tblLook` **之前**
- [ ] 多段 gridSpan 共存的表已拆表，后续 `doc.tables[n]` 索引已同步修正
- [ ] 数据行无 `cantSplit`，`trHeight` 均 `atLeast`
- [ ] 跨页长表首行有 `tblHeader`
- [ ] 图片尺寸走 `inline_shapes`，且 width/height 同步
- [ ] 新段落 parent 是 `doc._body`
- [ ] 一页内的图总高 ≤ 版心高 − 4cm
- [ ] 人员表行数 == 清单占位段数 == 证明材料 Heading 3 数
- [ ] `officecli validate` passed
