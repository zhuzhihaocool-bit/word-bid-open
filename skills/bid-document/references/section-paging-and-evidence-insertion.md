# 分节页码与图片证据入册（2026-12 沉淀，某省级电网公司 2 次框架 XXX 项目）

> 适用：投标文件里"正文从第 1 页起算、封面目录不编号"、"把官方查询报告/截图整本入册"、"证书按一人一页排布"这三类活儿。
> 本篇只写踩过、修过、验过的；没验过的不写。

---

## 一、分节页码：三节结构 + 一个会毁掉文档的坑

### 1.1 目标结构

```
节0 = 封面（无页脚）
节1 = 目录（无页脚，继承封面）
节2 = 正文（PAGE 域 + pgNumType start=1）
```

判断要求：用户说"正文是第一页，目录和封面没有页码"时，**不是**把页脚删掉就完事——
目录里的 `PAGEREF` 域会缓存页码，正文起始页若不是 1，目录条目页码全错。

### 1.2 致命坑：复制 sectPr 导致"文件已损坏"

**症状**：Word 打开报 `文件可能已经损坏`（`Documents.Open` 抛 `-2146822496`），
但 python-docx 能读、zip 完整、`document.xml` 能解析、`validate_doc` 也可能报 PASS。

**根因**：在目录末尾插入分节符时，`copy.deepcopy(文档级 sectPr)` 连带复制了
`<w:footerReference r:id="rId141"/>`。随后为让目录"无页码"而调用
`footer.is_linked_to_previous = True`，python-docx 会**删除 rels 里的 footer 关系**——
但刚复制的那份 sectPr 仍引用同一个 `rId141` → **悬空引用** → Word 判定损坏。

**诊断方法**（纯读 XML，30 秒）：

```python
import zipfile
from lxml import etree
z = zipfile.ZipFile(docx)
root = etree.fromstring(z.read('word/document.xml'))
rels = etree.fromstring(z.read('word/_rels/document.xml.rels'))
defined = {r.get('Id') for r in rels}
used = set()
for el in root.iter():
    for k, v in el.attrib.items():
        if k.endswith('}id') or k.endswith('}embed'):
            used.add(v)
missing = {u for u in used if u.startswith('rId') and u not in defined}
print('缺失关系:', missing)      # 非空即悬空引用
```

**正确做法**：复制 sectPr 时**先剥掉所有页眉页脚引用**，再插入分节符。

```python
new_sect = copy.deepcopy(doc_sect)
for tag in ('w:headerReference', 'w:footerReference'):
    for e in new_sect.findall(qn(tag)):
        new_sect.remove(e)
# 目录节不要 pgNumType
pn = new_sect.find(qn('w:pgNumType'))
if pn is not None:
    new_sect.remove(pn)
# 挂到"正文第一段之前"那个空段落的 pPr 里
prev_pPr.append(new_sect)
```

正文节保留自己的页脚引用不动，只设 `pgNumType start=1` 与 PAGE 域。

**验收三件套**：
1. Word 能打开（`ComputeStatistics(2)` 出得来）
2. 关系表无缺失（上面的诊断脚本返回空集）
3. 导 PDF 后：P1（封面）无页码、P2（目录）无页码、P3（正文首页）显示 `1`，
   且目录条目页码与正文实际页一致

---

## 二、官方查询报告整本入册（gsxt 43 页 / 信用中国 18 页）

### 2.1 先分清"报告"还是"截图"

| 材料 | 形态 | 用法 |
|---|---|---|
| 《企业信用信息公示报告》 | gsxt 邮箱收的 PDF，40+ 页 | **整本入册**，一页一图 |
| 《公共信用信息报告》 | 信用中国下载的 PDF，约 18 页 | **整本入册** |
| 网页查询截图 | 单张 PNG | 只在需要"某一屏"佐证时用（如股东表） |

用户说"报告都要放整体，不要只放封面"时，把 PDF **逐页渲染**后全部插入，不要挑页。

### 2.2 渲染与尺寸（A4 正好一页）

```python
import pymupdf
from PIL import Image

DPI = 200
mat = pymupdf.Matrix(DPI/72, DPI/72)
p = pymupdf.open(src)
for i in range(p.page_count):
    pix = p[i].get_pixmap(matrix=mat)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    img.save(f'pages/{i+1:02d}.jpg', quality=85, optimize=True)
```

- **200dpi + JPEG q85** 是体积与清晰度的平衡点：61 页约 20 MB
- 插入宽度 **15.6 cm**（版心 15.92 cm），A4 比例的图高约 22 cm，**正好一页一张**
- 段落间距全设 0（`space_before=0, space_after=0`），否则每页会顶出一行造成空白页

### 2.3 体积预警（要提前讲）

整本入册会让 docx 从 50 MB 涨到 **68 MB**、PDF 37 MB。
国网智采一般卡 100 MB 以内，但部分批次更严。提供降级方案：
- 页图降到 **150dpi** 或 **JPEG q75**，体积约减半，字仍可读
- 或者把报告作为**独立附件 PDF** 提交、正文只留首页

---

## 三、证书类材料排布：一人一页 vs 两两并页

### 3.1 判据是"方向"，不是"数量"

| 图片宽高比 | 类型 | 排法 |
|---|---|---|
| < 0.95 | 竖版（A4 证书、职称证内页） | **一页一张**，宽 12.6–13.8 cm |
| ≥ 0.95 | 横版（营业执照、备案函、横幅证书） | **两两并页**，宽 12.2–14.0 cm |

**用户明确要求过**："竖向的图片是为了清晰，不用正立" ——
竖版扫描件**不要旋转成正立**，旋转后变横向会把宽压到 14 cm、字更小。
（曾把军工涉密/价格鉴证/高新企业三张侧向扫描转正，结果反而缩字，被要求改回。）

### 3.2 组标题要"段前分页 + 与首图同页"

```python
pf.page_break_before = True     # 组标题另起页
pf.keep_with_next = True        # 标题不与首图分离
p.alignment = AL.LEFT           # 显式左对齐（模板段落可能继承居中）
```

首图必须**单独成段**（`keep_together` 不适用时的兜底），否则标题+图会被拆到两页。

### 3.3 人名 + 证书的标准写法（照历史标书抄）

不要自己发明。去历史标书里找同型章节，格式是：

```
姓名段（居中加粗，小四）
证书图段（居中）
姓名段
证书图段
……
```

从源文档直接提取原图（`a:blip@r:embed` → `part.related_parts[rid]._blob`），
**不要用 PDF 渲染**——渲染会把版式标题烤进图片。

### 3.4 扫描件自带大面积空白：按内容带裁切

刘朝阳那张职称证原图 1810×2560，但证书只占上半部分，下方 60% 是空白纸面。
按原始比例插入会显示成 13.0×18.4 cm 的"细条"，字极小。裁切方法：

```python
import numpy as np
a = np.array(Image.open(f).convert('L')).astype(int)
# 逐行统计内容像素，找出内容带
rowsum = (a < 190).sum(axis=1)
bands = []
inb = False
for i, v in enumerate(rowsum):
    if v > 15 and not inb: st = i; inb = True
    elif v <= 15 and inb: bands.append((st, i)); inb = False
print(bands)   # 取第一个带起到最后一个带止，留 12px padding
```

裁完 1440×1240（比例 1.16），按 13.8 cm 插入正常显示。

---

## 四、网页证据截图：登录态与截断

### 4.1 登录态按标签页持有 —— 绝不新开页

**这是最容易犯、代价最大的错**：用户登录好之后，助手 `ctx.newPage()` 或 `goto()` 跳走，
新页面没有登录态，用户得重登一遍。本项目连续两次让用户重登。

**正确姿势**：
```python
# 从现有标签页里挑出用户操作的那个
page = next(p for p in ctx.pages() if '%7B' in p.url())   # gsxt 详情页特征
await page.bringToFront()
# 只做：scrollTo / screenshot / 读取 DOM
# 不做：newPage() / goto() / reload()
```

必须让用户自己操作（搜索、过验证码、登录）时，就请他"在当前标签页里点"，助手只截图。

### 4.2 子域登录不互通

`shiming.gsxt.gov.cn` 登录成功 ≠ `www.gsxt.gov.cn` 已登录。
判断依据：**顶栏是否还显示"登录 注册"**。若显示，说明 www 域没会话，
必须从 www 侧的"登录"按钮走一次往返跳转。

### 4.3 视口截图会截断长表格

`page.screenshot()` 只拍当前视口，股东表/变更表会被切掉后几行（本项目第一次合成出来只剩 3 行）。
`elementHandle.screenshot()` 在 gsxt 会 `TimeoutError`。

**正确做法**：
```python
# 1. 整页截图
await page.screenshot({ path='full.png', fullPage=True })
# 2. JS 取目标区块的页面坐标（不是视口坐标）
c = await page.evaluate(() => {
  const h = [...document.querySelectorAll('div,span')]
      .find(e => (e.innerText||'').trim() === '股东及出资信息');
  const r = h.getBoundingClientRect();
  return { top: r.top + window.scrollY };
});
# 3. PIL 精确裁剪
Image.open('full.png').crop((240, c['top'], W-18, bottom))
```

**验收**：合成图必须包含表尾"共查阅到 N 条记录"那一行——含它才说明没被截断。

---

## 五、批量改段落的两个必守纪律

### 5.1 按标题文字定位 → 一律取 `[-1]`

文档里同名文字会在**目录**和**正文**各出现一次。按 `startswith` 找第一处，
命中的往往是目录条目。本项目因此两次翻车：
- 一次从目录开始删，**删掉 10 张表 + 86 段**
- 一次把说明段插进目录，**更新目录时被清空**

```python
hits = [i for i, ch in enumerate(body)
        if ch.tag == qn('w:p') and ''.join(ch.itertext()).startswith(标题)]
idx = hits[-1]          # 取正文
assert len(hits) >= 2, '只有一处，需人工确认是目录还是正文'
```

并加"保存后回读断言"：表格数、图片数、目标文字是否还在。

### 5.2 批量删段 → 先收集引用，再统一 remove

边遍历快照 `list(body)` 边 `remove()`，后续元素的 `getparent()` 会返回 `None`，
报 `AttributeError: 'NoneType' object has no attribute 'remove'`。

```python
to_remove = []
for k in range(start, len(body)):
    if 终止条件(body[k]): break
    if 命中条件(body[k]): to_remove.append(body[k])
for el in to_remove:
    par = el.getparent()
    if par is not None:
        par.remove(el)
```

---

## 六、交付前自检清单（本类任务专用）

- [ ] Word 能打开，`ComputeStatistics(2)` 出页数
- [ ] 关系表无缺失 rId（分节后必查）
- [ ] 无空白页（文本空且图 0 的页）
- [ ] 封面/目录无页码；正文首页显示 1；目录条目页码与实际一致
- [ ] 整本报告的页数 = 源 PDF 页数（43 / 18 逐页数过）
- [ ] 关键合成图含"表尾记录数"行，未被截断
- [ ] `validate_doc` FAIL=0（下划线空白 0、残留占位符 0）
- [ ] 文件体积与投标工具上限对照过，超了给降级方案
