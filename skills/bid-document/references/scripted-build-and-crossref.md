# 脚本化构建整册 + 交叉引用页码域

> 沉淀于 2026-11 某集团单位备选库报送材料（18 → 188 页，11 轮迭代，173 图）。
> 适用：结构固定、内容可枚举、需反复改的**报送材料 / 资格审查文件 / 资格证明材料册**。

## 0. 先决定：改文档，还是生成文档

| 场景 | 路线 |
|---|---|
| 已有成品，只改文字/换图/删段 | `pagination-and-fields.md`（修），或 officecli / edsdk 定点改 |
| 已有模板，内容要填 → 用 `fill_blanks` / `table_fill` / `generate_doc` |
| **结构要重排、内容来自多源、要反复改十几轮** | **本文：脚本化构建（唯一真源 = 脚本）** |

判断标准一句话：**同一份文档如果预计改 3 轮以上，就别手工排版**。手工改到第 5 轮时，"哪张图在第几页、哪个表填没填"已无人能答；脚本改只需改一行重跑。

## 1. 目录架构（照抄）

```
项目/
├── 报送材料.docx          ← 交付物（脚本产物，不要手改）
└── _build/
    ├── build_xxx.py       ← 唯一真源：所有文字、表格、图片引用都在这
    ├── names.json         ← 人员名单（姓名/性别/证号/年限/社保状态）
    ├── media_map.json     ← 姓名 → {cert: 证书图, social: 社保图}
    ├── projects.json      ← 业绩汇总（21 行 × 11 列）
    ├── src/
    │   ├── license/       ← 营业执照类
    │   ├── filing/        ← 备案证明类
    │   ├── rule/          ← 制度全文页（按页序 01..21）
    │   ├── qual*/         ← 各项资质证书
    │   ├── rank*/         ← 排名截图
    │   └── audit/{年}/    ← 审计报告逐页图（p01..p28）
    ├── toc_pdf.py         ← 两轮刷域 + 导 PDF
    └── out.docx           ← 中间产物，最后 os.replace 到正式名
```

**铁律**：素材图一旦落到 `src/` 就冻结，后续只改脚本。这样任何一轮返工都能**全量重建**，不存在"改了这里忘了那里"。

## 2. 交叉引用页码域（本项目的核心资产）

目标：表格里的"材料页码 / 起止页码 / 审计报告页码"不是死数字，而是 `{ PAGEREF 书签 \h }`，F9 刷新随分页自动变。

### 2.1 打书签（注意 pPr 顺序）

```python
_BM = [2000]

def add_bookmark(par, name):
    _BM[0] += 1
    s = OxmlElement('w:bookmarkStart'); s.set(qn('w:id'), str(_BM[0])); s.set(qn('w:name'), name)
    e = OxmlElement('w:bookmarkEnd');   e.set(qn('w:id'), str(_BM[0]))
    # bookmarkStart 必须在 pPr 之后，不能 insert(0)
    if par._p.pPr is not None:
        par._p.pPr.addnext(s)
    else:
        par._p.insert(0, s)
    par._p.append(e)
```

> 实测：直接 `insert(0)` 把 bookmarkStart 放到 pPr 前面，Word 仍能容错解析、PAGEREF 也算得出页码；但违反 OOXML 子元素顺序，遇严格校验器会报错。**按上面写法插在 pPr 之后**。

### 2.2 插域

```python
def add_pageref(par, bm_name, size=10.5, placeholder="—"):
    r1 = par.add_run(); f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin'); r1._r.append(f1)
    r2 = par.add_run(); it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve')
    it.text = " PAGEREF %s \\h " % bm_name; r2._r.append(it)
    r3 = par.add_run(); f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'separate'); r3._r.append(f2)
    r4 = par.add_run(placeholder); set_run(r4, size=size)
    r5 = par.add_run(); f3 = OxmlElement('w:fldChar'); f3.set(qn('w:fldCharType'), 'end'); r5._r.append(f3)
```

### 2.3 单元格语法（让表格数据自己声明域）

在 `cell_text()` 里加分支，数据表就能这样写：

| 写法 | 效果 |
|---|---|
| `"@REF:bk_c1"` | 只出页码 |
| `"@REF2:bk_1\|bk_2"` | 出"起页—止页" |
| `"@TREF:bk_aud2023\|2023年度财务审计报告（第\|页）"` | 文本+域混排 → 「2023年度财务审计报告（第 90 页）」 |
| 含 `\n` | 表头硬换行（`评估费用\n（万元）`） |
| 其他 | 普通文本 |

```python
if s.startswith("@REF:"):
    add_pageref(p, s[5:], size=size)
elif s.startswith("@REF2:"):
    b1, b2 = s[6:].split("|"); add_pageref(p, b1, size=size)
    set_run(p.add_run("—"), size=size); add_pageref(p, b2, size=size)
elif s.startswith("@TREF:"):
    bm, pre, suf = s[6:].split("|")
    set_run(p.add_run(pre), size=size); add_pageref(p, bm, size=size)
    set_run(p.add_run(suf), size=size)
elif "\n" in s:
    for i, part in enumerate(s.split("\n")):
        if i: p.add_run().add_break()
        set_run(p.add_run(part), size=size, bold=bold)
else:
    set_run(p.add_run(s), size=size, bold=bold)
```

### 2.4 书签命名规范

`bk_c{章}` / `bk_c{章}_{节}` / `bk_{专项}{序}`，例：`bk_c1_3`（一（三））、`bk_aud2023`、`bk_rule1`、`bk_rank2`。

给标题打书签的调用点 = 标题生成函数之后一行：

```python
h2(doc, "（三）内部质量控制系统")
add_bookmark(doc.paragraphs[-1], "bk_c1_3")
```

### 2.5 刷域必须两轮

```python
for _ in range(2):
    d.Repaginate()          # 先排版，让分页稳定
    d.Fields.Update()       # 再刷 PAGEREF（第一轮可能拿到旧分页）
    for i in range(1, d.TablesOfContents.Count + 1):
        d.TablesOfContents(i).Update()
```

只刷一轮的典型症状：审计报告页码差 1–2 页、目录页码与报送清单页码互相打架。

## 3. 横竖混合版面（扫描件附件）

扫描件里有 A4 横向报表（所有者权益变动表等），按竖版 15.5cm 插入会被压成 11cm 高、两张挤一页且字不可读。

```python
def add_scan_pages(doc, year, portrait_w=15.5, landscape_w=24.8):
    files = sorted(glob(...)); cur = "P"
    for f in files:
        w, h = PILImage.open(f).size
        want = "L" if w > h else "P"
        if want != cur:                       # 换向才切节
            sec = doc.add_section(WD_SECTION.NEW_PAGE)
            if want == "L":
                sec.orientation = WD_ORIENT.LANDSCAPE
                sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
                sec.left_margin = sec.right_margin = Cm(1.6)
                sec.top_margin = sec.bottom_margin = Cm(1.6)
            else:
                sec.orientation = WD_ORIENT.PORTRAIT
                sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
                sec.left_margin = sec.right_margin = Cm(2.54)
                sec.top_margin = sec.bottom_margin = Cm(2.54)
            clear_page_start(sec)             # ★ 必须清 pgNumType start，否则页码从 1 重来
            cur = want
        p = doc.add_paragraph(); pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.space_before = pf.space_after = Pt(0); pf.line_spacing = 1.0
        pf.first_line_indent = Pt(0)
        p.add_run().add_picture(f, width=Cm(landscape_w if want == "L" else portrait_w))
```

要点：
1. **换向才切节**，同向连续页共用一个节，否则节数爆炸；
2. `clear_page_start(sec)` 必须调（`sectPr/pgNumType` 会被继承，页码从 1 重来）；
3. 横向页宽 24.8cm（版心 29.7−1.6×2=26.5，留余量），纵向 15.2–15.5cm；
4. 图片段落 `line_spacing=1.0`，否则单倍行距放大后一页放两张。

## 4. 图片素材从 Word 源提取（不是从 PDF 截）

见 `asset-extraction-from-word.md`。核心一句：**优先用 Word 内嵌原图，不要用 PDF 渲染、更不要用截图**。

## 5. 坑清单（全部实际踩过）

| 症状 | 根因 | 处置 |
|---|---|---|
| 表格某列页码**空白**（不是"—"） | 批量 `str.replace` 用带缩进的多行串，首行前缀 `          [[` 不匹配 → **静默失败** | 逐行按单元格内容替换；改完 `grep` 计数确认 |
| `PermissionError` 写不进 docx | 预览面板持有文件句柄（无 WINWORD 进程、无 `~$` 锁文件也会拒写） | 构建到 `_build/out.docx` → `os.replace` 原子替换；失败回滚 `.bak` |
| PowerShell 报"找不到路径" | PS 5.1 传中文路径被解析成乱码 | **文件操作一律用 python**，不用 `Move-Item` / `Remove-Item` 处理中文路径 |
| `RPC_E_CALL_REJECTED 被呼叫方拒绝接收呼叫` | 连续两次 COM 会话，前一实例未退干净 | `DispatchEx` 独立实例 + `Quit()` 后 `sleep(2)`；残留无窗口 WINWORD 先清 |
| 表头被拆成三行（"评估费/用（万/元）"） | 列宽 1.5cm 且表头无换行控制 | 表头写 `"评估费用\n（万元）"`，`cell_text` 支持 `\n` → `add_break()` |
| 图片上下被裁切 | 素材是**拍照/截取件**（如 1729×1467 横版），不是整页扫描 | 改用 Word 内嵌原图（A4 竖版 1400×1979）；判据见 asset-extraction 文档 |
| 身份证混入材料 | 登记卡 docx 每人 3 张图，第 2/3 张是身份证正反面 | 只取宽高比 ≈0.71 的那张（会员证书），横向小图一律排除 |
| 目录页码与正文不符 | 只刷了一轮域，或改完没重导 PDF | 两轮刷域；**交 PDF 与 docx 必须同一次生成** |

## 6. 交付前自检 5 条

1. `validate_doc.py` FAIL=0（图数、表数、空白数对上预期）；
2. PDF 页数 = docx 页数（导 PDF 时 Word 已 repaginate）；
3. 目录页码 ⊂ 报送清单页码（抽 3 处交叉核对）；
4. 每个 `@REF` 书签都真实存在（`grep 'w:name="bk_' document.xml | wc -l` ≥ 域个数）；
5. 素材目录与脚本引用一致（脚本里引用的每个 `src/xxx.jpg` 都存在）。
