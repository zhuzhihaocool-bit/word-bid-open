# 截图/证明图入册 docx 的排版规范

> 适用：把网页截图、证书扫描件、系统查询记录等**外部证据图**插入投标文件的指定章节。
> 来源：2026-11-10 某集团单位备选库调整"信用及监管信息查询记录"章节入册实战。
> 前置：`web-evidence-capture.md`（怎么把图拍到合格）。

---

## 一、标准结构（四段式）

同一证据项下，按这个次序排，不要省：

```
【三级标题】 2、中国执行信息公开网查询结果
【说明段】   检索主体+检索条件+检索日期+未查询到什么+截图见下
【证据图】   整页截图（15.5cm）
【放大图】   仅当关键结论区缩后不可辨时补（15.5cm）
```

要点：
- 标题必须**独立中文序号**，与上级表格的序号口径一致（表格列"序号1/2/3"，标题就用"2、3、4"，承诺书顺延"5、"）
- 说明段一带**主体全称 + 统一社会信用代码 + 查询日期**，让评审不用放大图也能确认
- 每个标题设 `page_break_before = True`，**一证据一页**，避免标题落在上页页底、图跑到下页

---

## 二、图注与图片

### 2.1 图注

```python
cap = doc.add_paragraph()
pf = cap.paragraph_format
pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
pf.space_before = Pt(3); pf.space_after = Pt(1)
pf.line_spacing = 1.0
pf.first_line_indent = Pt(0)
pf.keep_with_next = True          # ★ 关键：防止图注与图分页
set_run(cap.add_run("图注文字"), size=10)
```

- **必须设 `keep_with_next = True`**，否则 Word 分页时会把图注留在上页底部
- 图注文案**不要在文字外层再套一层括号**（内部已有括号时会变成双括号）
- 图注字号 10pt 小于正文（正文 14pt），与正文区分

### 2.2 图片

```python
p = doc.add_paragraph()
pf = p.paragraph_format
pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
pf.line_spacing = 1.0
pf.first_line_indent = Pt(0)      # ★ 不加会继承正文首行缩进，图偏右
p.add_run().add_picture(path, width=Cm(15.5))
```

- **`first_line_indent = Pt(0)` 必设**：正文样式带首行缩进，图片段落会继承，导致图整体右移
- 宽度：纵向 A4 版心 15.9cm，图用 **15.5cm**；横向节 A4 用 24.8cm
- 每页最多 1 张整页截图（2 张会互相挤压、字变小）

### 2.3 ★ 往已有长文档的指定位置插图：先建后搬（2026-11 某国企单位，图"消失"过一次）

要把 N 张图插到长文档的**某个中间位置**（不是文末），最稳的顺序：

```python
# ✓ 正确：先在文末正常建（此时段落挂在 body 内、part 有效），全部建完再搬
new_paras = []
for png in pngs:
    p = doc.add_paragraph()                 # 加在文末
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(1)
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(png, width=Cm(14.6))
    new_paras.append(p._p)

for el in new_paras:                        # 逐个搬到锚点之前，顺序保持
    anchor.addprevious(el)
body.remove(old_placeholder_p)              # 最后删占位段
```

两种**错误写法**（都会静默失败）：

```python
# ✗ 段落已脱离 body，没有 part：
#   图字节写进了 rels，但 document.xml 里没有 r:embed 引用 → 文档里看不到图、体积却变大
p = doc.add_paragraph()
p._p.getparent().remove(p._p)
p.add_run().add_picture(...)

# ✗ CT_Body 自身没有 part 属性：
Paragraph(p_elem, body).add_run().add_picture(...)
# AttributeError: 'CT_Body' object has no attribute 'part'
```

### ★ 插图后必做的引用核验

`len(page.get_images())` 查不出"登记了但没引用"的图。必须查 XML：

```python
import zipfile
xml = zipfile.ZipFile(docx).read('word/document.xml').decode('utf8')
n = sum(1 for rid in range(r_first, r_last + 1) if f'r:embed="rId{rid}"' in xml)
assert n == 期望张数
```

### 多页扫描册（1 个 PDF → N 张图）的推荐参数

| 项 | 值 | 说明 |
|---|---|---|
| 渲染 | `Matrix(2.5, 2.5)` | A4 约 1488×2105 px，300dpi 级够印刷 |
| 插入宽度 | `Cm(14.6)` | A4 版心宽（21 − 3.17×2），等比缩放 |
| 段前/段后 | `Pt(0)` / `Pt(1)` | 每页一张时几乎不留白，否则会凭空多出一页 |
| 行距 | `1.0` | 图片段自带行距会撑高，必须归零 |
| 末页 | 先 `get_text()` 判空再决定删 | 源 PDF 常带只有水印的尾页（如"第17页 共17页"） |



---

## 三、页码列用域引用，不要手填

表格"页码"列指向截图页时，用书签 + `PAGEREF`：

```python
# 1) 在截图章节的三级标题上打书签
hp = h3(doc, "2、中国执行信息公开网查询结果")
add_bookmark(hp, "bk_shot1")

# 2) 表格单元格写占位标记，由构建函数转成域
["1", "中国执行信息公开网", "zxgk.court.gov.cn", "2026-11-12",
 "未查询到相关记录", "@REF:bk_shot1"]
```

好处：**版面一动，页码自动重算**。手填数字是页码错乱的根源。

**刷域必须两轮**（`Repaginate → Fields.Update` 循环两次），否则 `PAGEREF` 拿到旧分页。

---

## 四、什么时候要补"放大图"

**判定标准**：把原图缩到 15.5cm 宽、按 100% 打印后，**关键结论文字能否不放大就看清**。

必须补的典型场景：
- 结论在页面最底部一条细带里（如 zxgk 的黄底结果条）
- 结果表格行数多，关键格字号小
- 页面整体信息密度高，缩后正文只有 5–6pt

放大图做法（PIL）：

```python
im = Image.open(src)
w, h = im.size
crop = im.crop((0, int(h * 0.9285), w, h))     # 先渲一张确认没切字
crop = crop.resize((int(w * 3.2), int(crop.height * 3.2)), Image.LANCZOS)
# 上方加一条标题带（如"查询结果（上页截图底部结论条放大，便于核对）"）
# 四周留白 + 细边框
```

**裁切边界必须先出图目检**，凭比例猜会切掉字。

---

## 五、目录层级取舍

- 目录域 `TOC \o "1-2"` 只收 1–2 级 → 新增的三级标题（"2、3、4、"）**不会进目录**
- 这是**可接受的**：目录篇幅有限，证据截图属于附表性质；正文有说明段引导
- 若确需进目录，改 `\o "1-3"`，但会显著拉长目录（证据类标题多时慎用）

---

## 六、大文档（30MB+/150页+）的构建与验证链

### 6.1 构建

- 用**脚本化构建**（python-docx），不要手改 docx
- 改完先 `py_compile` 校验语法，再跑构建
- 图片路径用相对 `_build/` 的路径（`shots/xxx.png`），随项目目录走

### 6.2 COM 后处理必拆进程

**39MB 文档连续 COM 调用必崩**：

| 症状 | 原因 |
|---|---|
| `com_error: 命令失败` on `d.Save()` | 前一次调用的状态未释放 |
| `RPC_E_CALL_REJECTED 远程过程调用失败` on `ComputeStatistics` | Word 忙，拒绝新呼叫 |

**解法：一次进程只做一件事**

```bash
python post_step.py copy   # out.docx → 正式名
python post_step.py toc    # 刷目录域 + 保存
python post_step.py pdf    # 刷域 + 导 PDF
```

每步 `d.Close(False)` + `app.Quit()` + `time.sleep(2.0~2.5)`。

### 6.3 残留进程与锁文件

- Word 异常退出会留 `WINWORD.EXE`（`tasklist | grep -i winword`）
- 同时残留 `~$xxx.docx` 锁文件 → **下次打开报只读或保存失败**
- 处置顺序：`Stop-Process -Name WINWORD -Force` → 删 `~$*` → 再跑
- 预览面板持有 docx 句柄时 `os.replace` 会 PermissionError → 另存新名，旧版留作底稿

### 6.4 验证清单

| 检查 | 方法 |
|---|---|
| 结构合规 | `validate_doc.py`，要求 **FAIL=0**（脚本直调，MCP 会超时） |
| 标题都进去了 | python-docx 读 `Heading*` 样式段落，逐条比对预期标题 |
| 图片数与预期一致 | `zipfile` 数 `word/media/` 条目 |
| 页码域是否正确 | 导 PDF 后 `pymupdf` 读表格页文本，比对实际页号 |
| 排版目检 | 关键页 `get_pixmap(dpi=110)` 渲图，逐页看有无裁切/溢出/大空白 |

**PDF 页 ≠ 文档页码**：封面与目录常不编页码，差 2 页属正常，核对时要分清"PDF 第几页"和"页脚打印的页码"。

---

## 七、自检清单（交付前逐条过）

- [ ] 每个证据项有独立三级标题，序号与上级表格口径一致
- [ ] 说明段含主体全称 + 统一社会信用代码 + 查询/开具日期
- [ ] 每张图 `first_line_indent=0`、居中、宽度 15.5cm
- [ ] 图注 `keep_with_next=True`，无外层双括号
- [ ] 关键结论缩到 15.5cm 后仍可辨；不可辨已补放大图
- [ ] 表格页码列是**域引用**不是手填数字
- [ ] 刷域两轮后再导 PDF
- [ ] `validate_doc` FAIL=0
- [ ] PDF 目检：无裁切、无溢出、无异常大空白
- [ ] 图与表格页号能一一对应（PDF页/页脚页码两套口径都核）
