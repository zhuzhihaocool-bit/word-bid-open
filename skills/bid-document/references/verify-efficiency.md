# 改完之后的核验效率：只导你要看的那几页

> 沉淀于 2026-11-04 某国企单位（79MB / 557 页投标文件）。
> 用户原话："你导出 pdf 验证的时候，只导出对应修改的部分，速度不是可以更快嘛"
> —— 这是对的。整本导 PDF 一次 30–60 秒、40MB，改一处看一处是纯浪费。

## 一、核心结论

| 做法 | 耗时 | 产物 | 适用 |
|---|---|---|---|
| 整本导 PDF | 30–60s | 40MB+ | **只在交付时做一次** |
| 局部导（Range=3） | 2–5s | 0.3–1MB | 每轮改完核验 |
| 只取文字/图片引用 | <1s | 无 | 查结构、查图数、查尺寸 |

**铁律：改完核验一律走局部导出。整本 PDF 是交付物，不是验证工具。**

## 二、三种局部核验手段（按成本从低到高）

### 2.1 零成本：直接读 docx 的 XML（查结构类问题）

绝大多数"改对没有"根本不需要渲染，读 XML 就够：

```python
from docx import Document
from docx.oxml.ns import qn

d = Document(path)
body = d.element.body
kids = list(body)

WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'

# 查某标题之后有哪些元素、各是什么
for j, el in enumerate(kids):
    if el.tag == qn('w:p'):
        tx = ''.join(x.text or '' for x in el.iter(qn('w:t'))).strip()
        img = el.find('.//' + qn('w:drawing')) is not None
        ext = None
        if img:
            e = el.find('.//' + WP + 'extent')
            if e is not None:
                ext = (int(e.get('cx'))/360000, int(e.get('cy'))/360000)   # cm
        print(j, repr(tx[:40]), 'IMG%s' % (ext,))
```

这一招能查出：**图片显示尺寸**（判断换图成没成）、段落顺序、样式、分页属性。
本次换图的"旧图残留"就是靠这个抓出来的（旧图 12.4cm、新图 15.6cm）。

### 2.2 低成本：只导目标页（`export_pdf_range`）

```bash
# 按文本定位，自动导出该文本所在页
python export_pdf_range.py --doc 标书.docx --find "业绩5" --find "业绩6" --out-dir _parts

# 或直接给页范围
python export_pdf_range.py --doc 标书.docx --from 58 --to 60 --out part.pdf --render
```

底层就是一行 COM 调用：

```python
d.ExportAsFixedFormat(
    OutputFileName=out, ExportFormat=17,
    Range=3,          # wdExportFromTo
    From=pfrom, To=pto,
)
```

`--render` 会把每页渲染成 PNG，直接喂给视觉目检，省掉手工截图。

### 2.3 大文件降级：COM 打不开就走 PDF 切片

**79MB / 557 页的 docx，`Documents.Open` 直接报 `-2147023170 远程过程调用失败`。**
小文件（<1MB）秒开，纯 COM 对大文档的固有弱点，重试、换 DispatchEx、杀进程都无效。

处置：**不要跟 COM 死磕**。同目录通常已有交付用的整本 PDF，直接切片：

```python
import fitz
full = fitz.open('标书.pdf')
sub = fitz.open()
sub.insert_pdf(full, from_page=pfrom-1, to_page=pto-1)
sub.save(out)
```

`export_pdf_range.py` 已内置自动降级：COM 失败 → 找同名 PDF → 切片；
PDF 也没有才退回整本导（并提示先用 `convert_pdf`）。

## 三、定位页码的三种方式

| 方式 | 代码 | 适用 |
|---|---|---|
| 文本搜索 | `rng.Find.Text = '业绩5'; rng.Information(3)` | 最省事，`Information(3)` = wdActiveEndPageNumber |
| PDF 逐页 grep | `for i in range(n): if kw in pdf[i].get_text()` | 降级模式唯一选择 |
| 目录/书签 | `d.TablesOfContents(1)` | 目录已刷域时最快 |

**注意**：`Find` 会在正文里命中"目录页的条目"。若要精确定位正文，搜索词取
**正文独有串**（如"业绩5  粤芯半导体技术股份有限公司"整串），别只搜"业绩5"。

## 四、每轮改完的标准核验动作

```
1. 读 XML 查结构（零成本）   ← 数量/尺寸/顺序/样式
2. 局部导目标页（2-5s）       ← 排版、分页、图片落位
3. 视觉目检 PNG              ← 红章、字号、折行
4. 全部改完后整本导一次        ← 只在交付前
```

**不要**在第 2 步就整本导。本次 4 轮修改若每轮整本导，光导出就耗 4 分钟、
产出 160MB 临时文件。

## 五、★ 导出"卡死"的头号原因：中文长路径（2026-12 和平区城发，耗掉半小时）

### 症状

Word COM 调用 `ExportAsFixedFormat` / `SaveAs2(FileFormat=17)` 后**永不返回**：
日志停在"打开 ok 页数=419"，既不抛异常也不超时，PowerShell 挂到 120s/300s 被杀；
`ExportAsFixedFormat`（按页范围）和 `SaveAs2`（整本）都会中招。

### 对照实验（同一个 419 页 / 109MB 的 docx）

| 输出路径 | 结果 |
|---|---|
| `C:\temp\t1.pdf` | **132 KB / 2 页，秒成** |
| 项目目录下 60+ 字符的中文长名 | **永久挂起** |
| 同一路径的短文件名（`_chk_kb.pdf`） | 成功（说明不是"中文"本身，是**总长度**） |

### 结论

`Documents.Open` 不受影响（1.5s 就打开、`ComputeStatistics` 正常），
**只有导出那一步**对长路径敏感。判定技巧：**能读页数但导不出 = 先怀疑路径，别怀疑文档坏了**。

### 修法（脚本层已内置）

```python
import tempfile, shutil, uuid, os
tmpdir = os.path.join(tempfile.gettempdir(), 'wb_pdf_export'); os.makedirs(tmpdir, exist_ok=True)
tmp = os.path.join(tmpdir, 'e_%s.pdf' % uuid.uuid4().hex[:8])
doc.ExportAsFixedFormat(OutputFileName=tmp, ExportFormat=17, Range=3, From=a, To=b, ...)
shutil.move(tmp, 目标路径)      # move 是文件系统操作，不受路径长度影响
```

`export_pdf_range.py` / `batch_convert_pdf.py` / `refresh_fields_and_pdf.py`
三个脚本已统一内置 `safe_export()`，超长中文路径不再挂。

### 配套的两个 PowerShell 坑（同一轮踩到）

1. **`$p1+1` 会被当成两个参数**：`ExportAsFixedFormat($out,...,$p1,$p1+1,...)` 里
   `$p1+1` 被 PowerShell 拆成 `$p1` 和 `+1`，后面所有位置参数整体错位 → 调用挂起。
   必须先算 `$p2 = $p1 + 1` 再传。
2. **按行取 Cells 遇纵向合并直接抛 COMException**：
   `$table.Rows.Item($r).Cells` 在表格存在 `vMerge` 时报
   "无法访问此集合中单独的行，因为表格有纵向合并的单元格"。
   核验内容一律**从 XML 逐 `tc` 读**，别走 `Rows.Cells`。

### 收尾纪律

脚本被中断后 Word 会残留多个 `WINWORD.EXE`（各占 200–700MB 内存），并锁住 docx。
清理前先按**启动时间**区分归属：

```powershell
Get-Process WINWORD | Select-Object Id, @{n='MB';e={[int]($_.WorkingSet64/1MB)}}, StartTime
# 启动时间 = 本轮脚本时刻 → 我的残留，可 Stop-Process
# 启动时间 = 用户几小时前 → 别杀
```

无 `~$` 锁文件 = 没有用户正在编辑的文档，此时强杀不会丢数据。
