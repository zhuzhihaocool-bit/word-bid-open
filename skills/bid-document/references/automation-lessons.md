# Office 自动化编辑实战教训（2026-10 丙客户项目）

> 来源：连续 12 小时对同一 docx 文件进行 30+ 轮编辑的完整复盘。适用于所有需要自动填充/修改 Word 投标文件的场景。

## 〇、PDF 文字层清洗铁律（某项目编号 项目新增，2026-10-16）

**清洗"叠加文字"（去页码/去标签）前必须先审计全部文字块，日期/金额/编号等填空类文字必须白名单保留。**

- 投标 PDF 的文字层里混着两类内容：①排版叠加文字（序号标题、分区标签、页脚页码——可删）；②**关键信息填空**（合同签署日期"2024 1 30"、金额等——**绝不能删**）。
- 血泪案例：某项目编号 清洗 115 个附件时把 9 处合同日期填空一并删掉，而这正是采购文件"合同无法辨认签订日期=不予认可"条款打击的对象，等于自造废标风险。
- 标准做法（已工具化 `scripts/pdf_attachments.py clean`）：
  1. `--audit-only` 先审计，逐条看"将删除"清单；
  2. 日期类格式（`YYYY年M月D日` / `YYYY年M月` / `YYYY M D` / `M D`）默认白名单保留；
  3. 其他关键文字用 `--keep-pattern` 追加正则；
  4. 实跑自动 .bak 备份 + 回读验证（页数/图片数不变、残留仅白名单）。
- 相关：成品投标 PDF 常带电子签章（metadata producer 含 "UTC Trustable ESign"、每页 widget 域），附件需从 Word 源重转干净版（页码逐页一致，用文本层比对验证）。

## 一、工具选择铁律

### 单工具原则
同一文件在同一轮编辑会话中**只用一种工具**。officecli、edsdk、Word COM、python zipfile 各自维护独立的文档状态缓冲区，**混用必然导致互相覆盖**。

- officecli 编辑后必须 `officecli close` 释放文件
- edsdk 编辑后必须 `close_file` 释放文件
- Word COM 编辑后必须 `$doc.Close(0)` + `$word.Quit()`
- **切换工具前必须确认前一个工具已完全释放文件句柄**

### 各工具适用场景

| 操作 | 正确工具 | 不要用 |
|---|---|---|
| 修改 run 文字（保留下划线） | `officecli set path --prop text=val` | find/replace、Word COM Paste |
| 修改表格单元格 | `officecli set tbl/tr[N] --prop c1=...` | view text + grep 验证 |
| 插入图片 | `edsdk doc_insert_image` 或 Word COM `InlineShapes.AddPicture` | Word COM Range.Copy+Paste（会带周围文字） |
| 创建表格/标题 | `edsdk doc_insert_markdown` | 手拼 XML |
| 修改样式定义（如去编号） | python zipfile 字符串替换 | officecli raw-set（XPath 谓词不支持） |
| 全局文字替换 | `officecli set / --find old --replace new` | ❌ 返回 PASS 但可能静默失败 |
| 读取表格内容 | `officecli get tc --depth 3 --json` | ❌ `view text` 不显示表格内容 |
| 验证图片存在 | `zipfile` 读 media 数 + `raw document.xml | grep blip` | ❌ `view text` 不显示图片 |

## 二、officecli 陷阱

### find/replace 静默失败
`officecli set / --find old --replace new` 返回 exit code 0 但**可能不实际修改内容**。原因：
- 匹配文本含全角/半角混排、不可见字符
- 目标文本在表格单元格内
- 目标文本跨 run 边界

**规避**：每次 find/replace 后必须用 `officecli get` 或 `view text | grep` 读取验证。如果失败，改用 run 级别精准替换。

### view text 不显示表格和图片
`officecli view file text` 只输出段落级文字，**表格单元格内容和图片完全不可见**。用 view text + grep 验证表格/图片是**无效操作**。

正确验证方式：
```bash
# 表格单元格
officecli get file '/body/tbl[N]/tr[M]/tc[K]' --depth 3 --json
# 图片
officecli raw file /word/document.xml | grep -c '<a:blip'
# 或截图目检
officecli view file screenshot --grid auto -o output.png
```

### 常驻进程不刷盘
officecli 的 resident 模式在空闲超时后可能不将内存中的修改写入磁盘。**每次编辑完毕必须立即执行 `officecli close file`**，否则修改丢失。

#### ⚠ 沙箱环境下常驻模式完全失效（2026-10-14 某项目编号 实测，必须遵守）

在 WorkBuddy 沙箱 bash 中执行 officecli 时，**常驻进程跨调用不存活**，表现为：

```
warning: A previous session on xxx.docx ended without flushing; edits made after
2026-10-14T07:52:08Z may be lost. The file on disk is the last flushed version.
code: resident_died_dirty
```

此时 `set --find --replace` 返回 `success: true, matched: 1`（看起来成功了），但**磁盘文件完全没变**——因为修改只在已死掉的常驻进程内存里。`close` 还会回复 "already saved to disk; nothing to close"，极具误导性。

**唯一可靠做法：所有 officecli 调用一律加环境变量前缀，走同步单次执行**

```bash
OFFICECLI_NO_AUTO_RESIDENT=1 officecli set <file> / --find "旧" --replace "新" --json
```

**并且每次写完立即用 python zipfile 独立回读验证**（不要相信 officecli 自己的 get，它读的可能是内存态）：

```python
import zipfile
xml = zipfile.ZipFile(doc).read('word/document.xml').decode('utf-8')
print('旧词:', xml.count('旧'), '新词:', xml.count('新'))
```

判定标准：旧词归零 + 新词出现，才算真落盘。`scripts/reuse_template.py` 已内置该模式与回读校验，优先用它而不是手写 officecli 序列。

### find/replace 的意外好消息：跨 run 匹配可用
虽然历史上记过"find/replace 跨 run 边界可能静默失败"，但 2026-10-14 实测：**带下划线的日期字段（`__2026__年__7__月__20__日` 被拆成 6+ 个 run）跨 run 替换成功，且下划线格式完美继承**。officecli 按**可见文本**匹配（而非 XML 字面），这是它的正确行为。前提是上一条——必须 `OFFICECLI_NO_AUTO_RESIDENT=1`。

因此日期/编号类改写有两条通路：
1. 优先 `fill_blanks.py`（下划线空白专用，带 dry-run 与自动补下划线）
2. 次选 `reuse_template` / officecli find+replace（跨 run 可用，须同步模式 + 回读）

### .ps1 文件中文乱码
PowerShell 5.1 在中文 Windows 上将无 BOM 的 UTF-8 .ps1 文件按 GBK 解析，中文字符串全部乱码。

**规避**：
- 短脚本直接通过 PowerShell 工具内联执行
- 长脚本必须在文件头添加 UTF-8 BOM（`\xEF\xBB\xBF`）
- 或者改用 Python + subprocess 调用 officecli

## 三、edsdk 注意事项

### doc_replace_text 参数格式
参数名是 `ranges`（数组），不是 `range_begin/range_end`：
```json
{"file_id": "...", "ranges": [{"begin": 100, "end": 200}], "text": "新文字"}
```

### doc_find_and_replace 参数名
参数是 `old_text` / `new_text`，不是 `text` / `replace_text`。

### doc_replace_image 不支持改尺寸
doc_replace_image 只替换图片内容，**不改显示尺寸**（extent 属性不变）。需要改尺寸时：
1. 先用 PIL 预处理图片到目标尺寸
2. 再 doc_replace_image
3. 或用 zip 手术直接改 `<wp:extent cx=".." cy=".."/>`（1 px = 9525 EMU）

### doc_resolve_document_structure 不返回 run 级下划线
doc_resolve 返回段落级结构，但不包含每个 run 的 underline 属性。需要读取 run 下划线时，用 `officecli get --depth 3 --json` 代替。

### doc_replace_text 的格式继承与项目符号保护（2026-10-19 往来函实践）
- 替换文本**继承替换范围起点处字符的格式**：从加粗标签起点整段替换 → 全段继承加粗；从正文起点替换 → 全段常规。需要"标签粗+正文常规"混排时：先整段替换，再用 `doc_update_text_property` 批量纠偏（同值多 range 可一次调用：标签范围 bold:true、正文范围 bold:false 各一发）。
- 项目符号段（`\uf0b7`+2空格 开头）替换时从 `start+3` 开始，保留符号本身；段范围为半开区间 `[start, end)`，**从后往前**替换保证前部坐标不漂移。
- 域（如日期 SAVEDATE）可用整个域范围直接替换为固定文本（实测成功）；浮动图片（公章）锚定的段落只清文字、不删段——删段=图片一起丢失。

### doc_get_text_property 读值以 XML/渲染为准（2026-10-19）
写入后出现读值与最终 XML 不一致时（实测：同一 run 读 bold=True，但 document.xml 中为 `<w:b w:val="0"/>`），不要反复重试写调用——改用 zipfile 抽查 `word/document.xml` 的 run 级 `<w:b>` 复核，最终以 Word 渲染（导出 PDF 转图）为准。

### doc_to_image 不可用时的替代通道（2026-10-19）
doc_to_image 对 OneDrive 与工作区路径均报 file not found（本机实测）；渲染目检一律走：Word COM 打开 → `ExportAsFixedFormat(pdf, 17)` → pymupdf 转 PNG（目标 PDF 若已存在先改名移开）。

## 四、Word COM 注意事项

### Save() vs SaveAs2()
- `SaveAs2(path, format)` 保存到**同一路径**时会崩溃
- `Save()` 保存到打开时的路径，**始终可靠**
- 如果需要另存为新路径：`$doc.SaveAs2($newPath, 16)` 到**不同路径**是可以的

### Copy+Paste 带周围文字
`Range.Copy()` + `Range.Paste()` 会复制范围内**所有内容**（包括文字、图片、格式）。如果只想复制图片：
- 方法 1：`InlineShape.Range.Copy()` 只复制单个图片
- 方法 2：`InlineShapes.AddPicture(path)` 直接插入图片文件（推荐）
- 不要用大范围 Copy+Paste 来"搬运"证书图片

### 中文脚本必须内联
与 officecli .ps1 相同的编码问题。所有包含中文的 PowerShell 脚本必须通过 PowerShell 工具内联执行，或添加 UTF-8 BOM。

### Style 赋值语法
```powershell
# 正确
$p.Style = $doc.Styles.Item(-2)  # -2 = wdStyleHeading1
# 错误
$p.set_Style($doc.Styles.Item(-2))  # COM 对象没有此方法
```

## 五、编辑器实例管理

### 实例生命周期
- `present_files` 在预览面板打开文件 → editor_sdk 注册新实例（新 UUID file_id）
- `open_file` 在后台打开文件 → 可能复用已有实例或创建新实例
- 实例空闲 60 秒后自动释放（file_id 失效）
- **旧实例的 file_id 在释放后调用 save_file 会报错或静默失败**

### 正确流程
```
1. get_pool_status 确认当前活跃实例
2. 如果无活跃实例 → open_file 或 present_files
3. 用返回的 file_id 执行编辑
4. save_file 保存
5. close_file 释放
6. 下一步操作如果需要换工具 → 此时切换
```

### 旧实例覆盖风险
如果存在两个实例指向同一文件（例如 present_files 创建了一个、open_file 创建了另一个），**任何一个实例的 save_file 都会覆盖磁盘**，导致另一个实例的修改丢失。

**规避**：每次开始编辑前 `get_pool_status` 检查，只保留一个活跃实例。编辑完立即 `close_file`。

## 六、图片处理最佳实践

### 证书图片提取
从源 docx 提取图片的正确方式：
```python
import zipfile
z = zipfile.ZipFile(source_docx)
# 按关键词定位 blip 位置
doc = z.read('word/document.xml').decode('utf-8')
blips = [(m.start(), m.group(1)) for m in re.finditer(r'<a:blip[^>]*r:embed="(rId\d+)"', doc)]
rels = z.read('word/_rels/document.xml.rels').decode('utf-8')
rid2t = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="(media/[^"]+)"', rels))
# 提取指定位置的图片
data = z.read('word/' + rid2t[rid])
```

### 证书图片插入
```python
# edsdk 方式（推荐，实时可见）
edsdk doc_insert_image {"file_id": FID, "idx": insert_pos, "image_path": "/abs/path/img.png", "w": 540, "h": round(540*ih/iw)}
# 插入后必须补段落分隔符
edsdk doc_insert_paragraph {"file_id": FID, "idx": new_idx}

# Word COM 方式（可靠但不可实时预览）
$r = $doc.Content; $r.Find.Execute(anchor); $r.Collapse(0)
$shape = $r.InlineShapes.AddPicture($imgPath, $false, $true, $r)
$shape.Width = 420; $shape.Height = 300
```

### 图片尺寸计算
```python
from PIL import Image
iw, ih = Image.open(path).size
# 目标宽度（px, 96DPI），高度按比例
h = round(target_w * ih / iw)
# 转为 EMU（1px = 9525 EMU）
cx = target_w * 9525
cy = h * 9525
```

### 旋转扫描件
```python
img = Image.open(path)
img = img.transpose(Image.ROTATE_270)  # 顺时针90°转正
img.save(path)
```

### 文本框（Shape）内插图 —— 身份证/证件放进"指定框"（2026-10-14 授权委托书沉淀）

模板尾部"身份证复印件"框是**浮动文本框**（DrawingML `wps:wsp` + VML `<v:shape>` fallback 双份），
edsdk/officecli 的常规插图 API 进不去，必须走 **Word COM**：

```powershell
# 1) 定位框（按框内标签文字匹配）
foreach ($shape in $doc.Shapes) {
    $txt = $shape.TextFrame.TextRange.Text   # 如"...被授权人身份证复印件"
}
# 2) 插图到框内第1段开头；先插背面、再插正面（后插的落在最前，最终顺序=正、反）
$tr = $shape.TextFrame.TextRange.Paragraphs(1).Range
$tr.Collapse(1)                               # 1 = 折叠到起点
$imB = $tr.InlineShapes.AddPicture($backPath, $false, $true)
$tr2 = $shape.TextFrame.TextRange.Paragraphs(1).Range
$tr2.Collapse(1)
$imF = $tr2.InlineShapes.AddPicture($frontPath, $false, $true)
```

配套要点：
- **框内段落结构**：通常 3 个空段 + 底部 1 个标签段（标签勿动）；图片插第 1 段即显示在框顶
- **图片源**：可从往期成品 docx 提取复用（同一法人/被授权人跨项目同人）
- **验证**：`$shape.TextFrame.TextRange.InlineShapes.Count` 应为 2；渲染 PDF 目检两个框都装满

### ⭐ COM 图片缩放铁律（血泪教训，勿试错）

| 错误做法 | 结果 |
|---|---|
| `$im.Width = 88` / `$im.Height = 58` 直接赋值 | **COMException 抛异常**（部分环境必现） |
| 反射 InvokeMember("Width", SetProperty) | 同样抛异常 |
| 只设 `ScaleHeight` 不设 `ScaleWidth` | 尺寸映射诡异（56% 反而放大到 284pt） |

**唯一正确姿势**：`ScaleWidth` + `ScaleHeight` 同设（百分比），且**必须先算准基准**：

```
显示尺寸(pt) = 原生尺寸(pt) × Scale%
原生尺寸(pt) = 像素 / DPI × 72        ← DPI 必须逐图读取！
```

- 原图 DPI **不统一**（同批扫描件实测 96 / 220 并存）→ 逐图 `Image.open(f).info['dpi']` 算 Scale
- 目标：`ScaleHeight = 目标高pt / 原生高pt × 100`；宽度锁纵横比后等于同比例
- 实战值（高 55pt，1706 项目）：96dpi 图 16.37% / 220dpi 图 41.6%–45.3%——**同目标高度下比例差近 3 倍**
- 验证：插完逐个读 `$im.Width / $im.Height` 确认与目标一致（如 83.2 × 55pt）

### PIL 预调 DPI 备选路线（免缩放操作）

若不想在 COM 里缩放：先用 PIL 把图片 DPI 元数据改成"原生尺寸=目标显示尺寸"，插入后即为正确大小：

```python
dpi = px / target_pt * 72   # 例：678px 宽、目标 83.2pt → dpi ≈ 586
im.save(out, 'PNG', dpi=(dpi, dpi))
```
注意：某些 Word 版本会按 `a14:useLocalDpi` 忽略 DPI 元数据——**插入后仍要回读尺寸验证**，不一致就回退到 Scale% 路线。

## 七、验证方法论

### 分层验证
```
1. 文件级：officecli validate → 无错误
2. 结构级：python zipfile 检查 document.xml 中的关键标记
3. 内容级：officecli get cell / doc_find 读取实际内容
4. 视觉级：officecli screenshot --grid auto → Read 目检
```

### 千万不要用
- ❌ `officecli view text | grep` 验证表格内容（view 不显示表格）
- ❌ `officecli view text | grep` 验证图片（view 不显示图片）
- ❌ 仅凭工具返回的 exit code / "success" 判断（officecli find/replace 可能静默失败）
- ❌ 仅凭内存中的 get 结果判断（resident 可能未刷盘）

### 正确验证
```bash
# 每次修改后立即验证
officecli get file target_path --depth 3 --json | python -c "检查内容"
# 或截图目检
officecli view file screenshot --grid auto -o check.png
```

## 八、下划线填充标准流程

### 问题
投标文件模板中的填空格式为：`标签文字：______（下划线空白）______`。需要将内容填写到下划线上，而不是写在下划线外面。

### 正确做法
1. 用 `officecli get --depth 3 --json` 读取段落的所有 run
2. 找到满足以下条件的 run：
   - `text` 为纯空格且长度 ≥ 2
   - `format.underline == "single"`
3. 用 `officecli set run_path --prop text="填充值"` 替换该 run 的文字
4. 下划线格式随 run 自动保留

### 如果找不到下划线空白 run
可能空白和标签合并在同一个 run 里（如 `"（全称、公章）______"`）。此时：
- 用 `officecli set run_path --prop text="（全称、公章）填充值"` 替换整个 run 的文字
- 下划线格式随 run 保留

### 如果需要追加到已有文字后面
- 用 `officecli set run_path --prop text="已有文字追加值"`
- 如果 run 没有下划线，追加后用 `officecli set run_path --prop underline=single` 补上

## 九、评分索引表标准做法

### 用 edsdk doc_insert_markdown 一次成型
```python
MD = """# 评分索引表

**一、资格审查项**

| 序号 | 评审内容 | 合格条件 | 页码 |
| --- | --- | --- | --- |
| 1 | 企业营业执照 | 副本复印件 |  |
...

**评分项**

| 序号 | 评审因素 | 分值 | 评分标准说明 | 页码 |
...
"""
b64 = base64.b64encode(MD.encode('utf-8')).decode('ascii')
edsdk doc_insert_markdown {"file_id": FID, "idx": pos, "base64_markdown": b64}
```

### 注意
- markdown `##` 会套 Heading 2 样式（该样式可能带自动编号），小标题改用 `**加粗正文**` 规避
- markdown 表格自带边框（单线 CBCDD1），如需黑色边框用 `doc_set_table_properties` 覆盖
- `doc_insert_markdown` 会自动分出段落，标题和表格不会合并在同一段

## 十、样式级修改

### 移除标题样式自动编号
Word 的 Heading 1-9 样式可能自带多级编号（显示为"第一章""1.1"等）。移除方法：

```python
import zipfile, re, os
# 读取 document.xml 中的 styles.xml
z = zipfile.ZipFile(docx_path)
styles = z.read('word/styles.xml').decode('utf-8')
# 找到目标样式块，移除 <w:numPr> 节点
# 只能用字符串替换（不能用 ElementTree，会破坏格式）
# 在 styleId="1" 的 <w:style> 块内删除 <w:numPr><w:numId w:val="1" /></w:numPr>
```

### 注意
- Heading 1-9 样式通常共享同一个 numId，移除一个样式会影响其他级别
- 只移除实际使用的标题级别的 numPr，或全部移除后逐级重建
- 修改前备份，修改后 officecli validate 验证

---

# 补遗一：officecli batch / raw-set 深水区（2026-10-15 某项目编号 项目）

## 十一、batch 原子性铁律

`officecli batch` 是**原子操作**：任一条失败 → 全部回滚（返回 "atomic: no changes were applied"）。
返回信息必须看汇总行 `N succeeded / M failed / T total`，**不能只看最后一条的 Updated**。

- 有 failed：先修 batch JSON（常见是 UNSUPPORTED props），整套重跑，不要试图补跑
- 典型 UNSUPPORTED：`tbl` 级不支持 font/size/bold，`tr` 级不支持 bold —— 表格格式必须写到 **tc 级**
- batch 后仍要 `officecli validate` + 回读抽查，脚本返回成功 ≠ 内容正确

## 十二、raw-set 正确姿势与 rPr 顺序铁律

raw-set 语法（没有 --input，XML 直接跟 --xml）：

```bash
officecli raw-set <file> /document --xpath "//w:tbl[6]" --action replace --xml '<w:tbl>...</w:tbl>'
# action: append / prepend / insertbefore / insertafter / replace / remove / setattr
```

**rPr 子元素顺序铁律**（顺序错 → validate 报 "unexpected child element"）：

```
rFonts → b → bCs → i → iCs → ... → sz → szCs → color
```

即 `<w:b/>` 必须**在** `<w:sz>` **之前**。手工构造表格 XML 时，
错误写法 `<w:rFonts/><w:sz/><w:b/>` 会引入 19 个 schema 错误；正确为 `<w:rFonts/><w:b/><w:sz/>`。

**使用纪律**：
- raw-set 前先 `cp` 备份 docx（脚本套用失败可随时回滚）
- xpath 匹配不到元素会报错并提示已注册命名空间前缀（a/c/mc/p/r/v/w/wp/...），无需在 --xml 里声明 xmlns
- raw-set 后立即 `officecli validate`；有 schema 错误即刻从备份恢复
- 给没有 tcPr 的 tc 补属性用 `--action prepend`（append 会放在段落后，schema 报错）

## 十三、图片插入（officecli picture）

```bash
# 宽高必须带单位！裸数字会被解释为 EMU（width=5 会渲染成 5 EMU ≈ 隐形）
OFFICECLI_NO_AUTO_RESIDENT=1 officecli add <file> '/body/p[N]' --type picture \
    --prop src="<abs.png>" --prop width=14.65cm --prop height=8.71cm
```

- align 不是 picture 的属性 → 插图后对**段落** `set /body/p[N] --prop align=center`
- 占位符清理：插图后占位符是 run[1]、图片是 run[2]；`remove /body/p[N]/r[1]` 删占位符
- 从其他 docx 提取图片：`zipfile` 读 `word/media/`；截图类图片先 PIL 处理（遮盖用户名/敏感信息）

## 十四、win32com 批量转换（Word COM）

**教训**：PowerShell 工具直调 Word COM 批量循环曾异常退出（exit 1 无输出）。
**稳定路线** = venv python + win32com.client：

```python
import win32com.client
word = win32com.client.DispatchEx("Word.Application")
word.Visible = False; word.DisplayAlerts = 0
d = word.Documents.Open(src, ReadOnly=True)   # ReadOnly 防锁
pages = d.ComputeStatistics(2)                 # wdStatisticPages
d.ExportAsFixedFormat(pdf, 17)                 # 17 = wdExportFormatPDF
d.Close(False)
word.Quit()
```

现成脚本：`scripts/batch_convert_pdf.py --dir "<目录>"`。运行必须用
`<你的用户名>/.workbuddy/binaries/python/envs/default/Scripts/python.exe`。

## 十五、PDF redaction 清洗必须过脑（日期白名单）

用 pymupdf redaction 删除"扫描图+文字层"PDF 的叠加文字时（详见本文件「〇、PDF 文字层清洗铁律」与
`references/pdf-attachment-pipeline.md`）：

- `apply_redactions(images=PDF_REDACT_IMAGE_NONE, graphics=PDF_REDACT_LINE_ART_NONE)` —— **不加这两个参数会把扫描图也删掉**
- `fill=None` 不留白块
- **⚠ 删除前必须审计文字块内容**：曾把合同签订日期填空（"2024 1 30"）当装饰文字误删，
  而合同日期无法辨认 = 业绩不予认可
- 现成工具：`word-bid:clean_pdf_text` / `scripts/pdf_attachments.py clean`（内置白名单+回读验证），先 --audit-only

## 十六、格式一致性全文残留检查

多份文档联动改版后（如统一"三级复核"口径、清除旧项目名），用统一脚本扫描：

```python
for kw in ['旧项目名','旧场景词','四级','盛源','电科']:
    if kw in full_text: print('残留:', kw)
```

不要一处处肉眼翻。markdown 源文件时代直接在 md 源上跑扫描，重新生成即可。

## 十七、团队协作：成员中断的接管与续跑（2026-10 某化工集团 5 轮迭代实测）

**现象**：长任务里成员（plan-writer 等）被上游端点故障打断——`Cloudflare 520`、`enable_thinking 参数错误`、`timed out`。一次 50 分钟的工作可能在构建前一刻中断。

**第一动作：查工作留痕，别重跑**（省 30-50 分钟）
```bash
ls -la plan_part*.py bid_builder.py        # 脚本 mtime = 成员改到哪一步
grep -n "案例三\|内控制度_0\|S曲线" plan_part*.py   # 目标内容是否已写入脚本
md5sum <docx>                              # 主文档是否已重建
```
脚本已改完但主文档未重建 = **只差构建与验证**（工具活），主理人直接接管；脚本未改完才需要续派。

**第二动作：区分"内容活"与"工具活"**
- 内容活（写章节、拟定文案）→ 必须由成员产出，主理人不代写
- 工具活（构建、导 PDF、扫页码、跑校验）→ 主理人亲自接管，不占成员时间也不受端点影响
- 用户催"流程太长"时：**先把文字发给用户过目**（脚本里 grep 出段落即可），审定后再跑构建，别让用户等完整流水线

**第三动作：接管后必须做的三件事**
1. 先 `cp` 备份当轮脚本与 docx 到 `_backup_rN/`（保留可回退点）
2. `py_compile` 全部脚本再构建（成员可能改到一半，语法错要早发现）
3. 构建→页码两轮→双层校验→PDF 目检，一步不省；完成后在汇报里说明"成员被 X 故障中断，其脚本改造已完成，我接管构建与验证"

**反面教材**：不要在成员中断后直接重新派一份完整任务书——成员已完成 80% 脚本改造，重跑会覆盖或用不同写法覆盖，还会再耗一轮 50 分钟。

## 十八、多轮迭代的版本纪律（r1→r5 实战）

方案每轮都改（补章、加案例、插图、改格式），版本管理不当会失控：

- **每轮固定命名**：`_backup_r2/`、`_backup_r3/`… 覆盖存"当轮开工前的脚本 + docx"
- **每轮记录三件**：新 MD5、字数/页数/图数/表数增量、目录页码核验结果（写进 `_review/修订记录_rN.md` 与项目日志）
- **用户外改的识别**：用户可能在预览里手动改文档 → MD5 与上轮不符。判据不是 MD5 本身，而是**结构指标是否一致**（段落数/表格数/图片数/汉字数）；指标一致 = 仅 Word 重存导致 MD5 变化，可安全继续；指标变了 = 有内容改动，需先 diff 定位再动手
- **改动范围与原方案比对**：`difflib.SequenceMatcher` 对段落列表和表格单元格列表分别比对，能精确定位"用户改了什么/成员改了什么"

## 十九、脚本化重建整册时的六种"静默失败"（2026-11 某集团单位 11 轮实测）

这一轮返工最多的不是排版本身，而是**六种不报错的失败**——脚本 exit_code=0、文档也能打开，但内容错了。

### 19.1 批量 `str.replace` 静默不生效 ★最高频

```python
# ✗ 看着对，实际一次都没替换成功
s.replace('''           ["2023年度", "26,435.34", ""],''',
          '''           ["2023年度", "26,435.34", "@REF:bk_x"],''')
```

首行前缀 `          [[`（10 空格＋两个方括号）与脚本实际缩进不符 → `replace` 原样返回，**不抛异常**。

- **症状**：PDF 里该列**空白**（连占位符"—"都没有），因为单元格数据本来就是空串；
- **排查**：`grep -c '@REF' build.py` 期望 3、实际 0；
- **正确做法**：按**单元格内容**逐行替换，不带缩进 —— `s.replace('"769.91", ""]', '"769.91", "@REF:bk_aud2023"]')`；
- **自证**：改完立刻 `print(s.count('@REF'))`。

### 19.2 改了脚本没重跑 / 跑错脚本

多轮迭代时 `build_a.py`、`build_b.py` 并存，容易跑老版本。**规范**：一个项目只留一个 `build_*.py`，历史脚本移入 `_build/_deprecated/`；每次跑完核对产物 mtime 与体积变化。

### 19.3 `PermissionError` 写不进 docx

预览面板或残留 Word 持有句柄，**即使没有 WINWORD 进程、没有 `~$` 锁文件**也照样拒写。

```python
new, orig, bak = "_build/out.docx", "材料.docx", "材料.docx.bak"
try:
    if os.path.exists(orig): os.replace(orig, bak)
    os.replace(new, orig)
    if os.path.exists(bak): os.remove(bak)
except Exception:
    if os.path.exists(bak) and not os.path.exists(orig):
        os.replace(bak, orig)          # 回滚
```

**不要用 `shutil.copy` 覆盖**（半写状态会毁掉原文件）。

### 19.4 命令行工具传中文路径变乱码

在 PS 5.1 里用 `Move-Item` / `Remove-Item` / `Copy-Item` 处理含中文的路径，路径被解码成乱码 → 报"找不到路径"。

**铁律**：中文路径下的文件操作**一律用 python**（`os.replace` / `os.remove` / `shutil.*`），不绕命令行。

### 19.5 Word COM `RPC_E_CALL_REJECTED 被呼叫方拒绝接收呼叫`

连续两个 COM 会话（先 build 再 toc_pdf）时，前一实例未退干净 → 第二次 `Documents.Open` 抛此错。

```python
app = win32.DispatchEx('Word.Application')   # ★ 独立实例，不用 EnsureDispatch
...
d.Close(0); app.Quit(); del d, app
time.sleep(2.0)                              # ★ 等实例真正退出
```

已中招时：查 `Get-Process WINWORD`，**没有窗口标题**的实例（`MainWindowTitle` 为空）即自动化残留，确认无用户文档后清理再跑。

### 19.6 图片内嵌 JPX（JPEG2000）无法嵌入 Word

审计报告 PDF 中 `extract_image` 取出的 `ext='jpx'`，python-docx 与 Word 均不支持。

**处置**：整页渲染 `page.get_pixmap(dpi=150, colorspace=pymupdf.csRGB).tobytes("jpeg", jpg_quality=78)`；82 页约 17MB，编号与红章均可辨。150dpi 是下限，日期/编号类页面建议 250dpi 复核。
