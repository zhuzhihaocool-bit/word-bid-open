# 从 Word 源提取图片素材（证照、资质、排名页）

> 沉淀于 2026-11 某集团单位报送材料。需求："从某份历史投标文件里把营业执照 / 备案证明 / 制度 / 资质证书 / 排名截图搬过来，**不要源文件的标题**"。

## 0. 三条铁律

1. **只用 Word 内嵌原图**——不用 PDF 渲染，更不用截图。PDF 渲染会引入二次压缩；截图必然带页面留白和缩放失真。
2. **先认图，再搬图**——同一章节下常混着"要的"和"绝对不能要的"（身份证、查询单、无关页）。搬之前每张都要过一遍。
3. **来源要辨清**——同一项目下常有多份 Word（汇编 / 定稿 / 模板），**内容不一样**，搬错就白做。

## 0.5 两个"静默漏图"的格式坑（2026-11-13 某国企单位实测，必须先确认）

Word 里的图有两套完全不同的 XML 表示，**只认一套就会得到 0 张且不报任何错**：

| 格式 | XML 路径 | 常见于 |
|---|---|---|
| DrawingML | `<w:drawing>` → `<a:blip r:embed="rIdN"/>` | 新版 Word 直接插入、粘贴的图 |
| **VML** | `<w:pict>` → `<v:imagedata r:id="rIdN"/>` | **由 PDF / 扫描件转换来的 docx**、早期版本兼容文档 |

实测现场：某土地项目 `v1.73_20261026.docx` 里 92 张扫描页**全部**是 VML，
按老写法只找 `a:blip` → 提取结果 0 张、无告警，差点误判"这份文件没有图"。

**动手前先探一次**：

```bash
# VML 有几个（>0 就必须用双格式提取）
unzip -p 投标文件.docx word/document.xml | grep -c 'w:pict'
# DrawingML 有几个
unzip -p 投标文件.docx word/document.xml | grep -c 'a:blip'
```

另一个同类坑：**图片常被放在表格里**（身份证正反面放 1×2 表、证书缩略图放 2×2 表）。
表格 `w:tbl` 不是 `w:p` 的子元素，只遍历段落会**整块漏掉**。

```python
VML_NS = "urn:schemas-microsoft-com:vml"

def collect_rids(el):
    """一个元素下所有图片 rId（DrawingML + VML 双格式，保持文档顺序）"""
    rids = []
    for b in el.findall(".//" + qn("a:blip")):
        rid = b.get(qn("r:embed"))
        if rid:
            rids.append(rid)
    for im in el.findall(".//{%s}imagedata" % VML_NS):
        rid = im.get(qn("r:id"))
        if rid:
            rids.append(rid)
    return rids
```

遍历时 `w:p` 和 `w:tbl` 都要作为条目产出（表格条目的 text 用首格文本前缀，便于定位）。
`scripts/extract_docx_images.py` 自 2026-11-13 起已内置这两点，直接用脚本即可，不必手写。

**判据**：list_only 输出的 `images` 总数 < 你肉眼看到的图数 → 90% 是漏了 VML 或表格。

## 1. 标准提取器（按段落索引，可复现）

```python
import docx, io, os
from docx.oxml.ns import qn
from PIL import Image

def collect(doc_path, ranges: set, outdir: str, max_w=1400, quality=84):
    """只取 ranges 内段落里的图，按出现顺序编号落盘"""
    d = docx.Document(doc_path)
    os.makedirs(outdir, exist_ok=True)
    pi, got = 0, []
    for ch in d.element.body.iterchildren():
        if ch.tag != qn('w:p'):
            continue
        if pi in ranges:
            for blip in ch.findall('.//' + qn('a:blip')):
                rid = blip.get(qn('r:embed'))
                if not rid: continue
                im = Image.open(io.BytesIO(d.part.related_parts[rid].blob)).convert("RGB")
                r = min(max_w / im.width, 1.0)
                if r < 1.0:
                    im = im.resize((int(im.width*r), int(im.height*r)), Image.LANCZOS)
                fp = os.path.join(outdir, f"{len(got)+1:02d}.jpg")
                im.save(fp, quality=quality, optimize=True)
                got.append((fp, im.size))
        pi += 1
    return got
```

**为什么用段落索引**：`doc.paragraphs[i]` 与 body 子元素序号一致（表格另计），定位后可以反复复现同一批图，也便于在脚本里写注解"取 1159 段（探矿权）"。

## 2. 定位：先找标题，再看图密度

```python
pi = 0
for ch in d.element.body.iterchildren():
    if ch.tag != qn('w:p'): continue
    p = docx.text.paragraph.Paragraph(ch, d)
    n = len(ch.findall('.//' + qn('a:blip')))
    if '探矿' in p.text or n:                # 关键词 or 有图
        print(pi, 'img%d' % n, p.text.strip()[:70])
    pi += 1
```

一眼就能看出"哪个标题下挂了几张图"，再决定 `ranges`。大文件（169MB / 1211 段）扫一遍约 60s，可接受。

## 3. 三类必须剔除的图

### 3.1 身份证（最高频事故）

人员登记卡 docx 里**每人 3 张图**：会员证书 + 身份证正面 + 身份证反面。

| 图 | 尺寸 | 宽高比 | 处置 |
|---|---|---|---|
| 中评协《正式执业会员证书》 | 1485×2100 | **0.71**（A4 竖） | ✅ 要 |
| 身份证正/反面 | 700–900 × 450–520 | **1.47–1.65**（横） | ❌ 剔除 |

判据：`w > h` 且面积小 → 身份证。**别靠文件名**（文件名往往只写"登记卡"）；也别靠顺序（有 2 张的、有 3 张的）。

### 3.2 拍照/截取件（"图片被裁断了"）

| 图 | 尺寸 | 性质 |
|---|---|---|
| `03_房地产估价机构资质_p1.jpg` | 1729×1467（1.18:1） | ❌ 拍照/裁切，上下边框被切 |
| 汇编 docx 内嵌 | 1400×1979（0.71:1） | ✅ 整页扫描 |

判据：**A4 证照的宽高比必接近 0.71**。凡 1.0–1.4 的"证书图"，八成是被裁过或拍歪了。用户会一眼看出"这个证书被截断了"。

### 3.3 同名不同物

一次事故：用户说"某国企单位的证明文件是齐全的"，先取了 `某某评估-资格证明材料汇编-20261105.docx`（13MB，46 图）——里面**没有**探矿权证书；探矿权在 `【某某评估】某国企单位-投标文件-20261117（定稿）.docx`（169MB）第 1159 段。

**处置**：动手前先对每份候选 Word 跑一次"标题 + 图数量"扫描，列表对照，确认目标在哪份。

## 4. 提取后必做的两次目检

### 4.1 拼缩略图墙（一次看 9–20 张）

```python
from PIL import Image, ImageDraw
tiles = sorted(glob.glob("src/qual/*.jpg"))
W, H, cols = 330, 470, 3
rows = (len(tiles) + cols - 1) // cols
sh = Image.new("RGB", (cols*(W+10)+10, rows*(H+22)+10), "white")
dr = ImageDraw.Draw(sh)
for k, f in enumerate(tiles):
    im = Image.open(f); im.thumbnail((W, H))
    x, y = (k % cols)*(W+10)+8, (k//cols)*(H+22)+18
    sh.paste(im, (x, y)); dr.text((x, y-13), str(k+1), fill="red")
sh.save("check.jpg", quality=85)
```

一次调用就能确认："1 探矿权 / 2 证券资格 / 3-4 证券名录 / 5 房估 / 6 土估信用等级"——比逐张看省 10 倍时间。

### 4.2 大图核验（仅对关键图）

- 证照类：边框是否完整、编号与有效期是否可读、红章是否清晰；
- 排名类：本机构那一行是否有红框标注、名次是否与正文一致；
- 制度类：是"封面 + 正文"还是只有正文（缺封面要补）。

## 5. 素材落盘规范

```
src/{用途}/{序号}.jpg      # 用途 = license / filing / rule / qual / rank / audit/{年}
src/{用途}/                # 逐人素材用 {序号}_{姓名}.jpg
```

- 宽度上限 1250–1400px、`quality=84`（证照）/`78`（扫描页），单张 250–450KB；
- **不要**再压缩到 800px 以下：证照编号会糊，评审核查时看不清等于没有；
- 82 页审计报告按 1500px/78 约 17MB，人员证书 40 张约 13MB，属正常量级。

## 6. PDF 里确实是唯一来源时

若 Word 源确实找不到（例如只有 PDF 扫描件），才退回 PDF 渲染，且：

```python
pix = page.get_pixmap(dpi=250, colorspace=pymupdf.csRGB, alpha=False)
```

- 内嵌图若是 **JPX（JPEG2000）**，Word 不支持嵌入 → 必须整页渲染成 JPEG；
- 250dpi ≈ 2068×2924，缩到 1400 宽仍清晰；150dpi 是下限（再低编号不可辨）；
- 渲染后同样要按"宽高比 ≈0.71"验一遍是否整页。

## 7. 入册：把图放回新标书（一图一页 + 页数自校验）

提取只是前半程。资质件入册是"一个占位符塞几十张扫描页"的活——某国企单位项目
6 处占位、103 张图、其中一家审计报告 28 页。手工拖图必漏页、错序、撑破版面。

用 `place_images_by_anchor`（`scripts/place_images_by_anchor.py`）：

```json
{"max_height_cm": 23,
 "jobs": [
   {"anchor": "（此处插入营业执照副本复印件", "drop_anchor": true,
    "images": ["src/license/01.png", "src/license/02.png"]},
   {"anchor": "（一）2023年度企业财务报告", "drop_anchor": false,
    "images": ["src/audit/2023_001.jpg", "... 共 28 张"]}
 ]}
```

先 `dry_run=True` 看两件事：**锚点命中段落索引**、**每张图的排版尺寸**；再实跑。

### 7.1 四条排版约束（都踩过）

| 约束 | 不做的后果 |
|---|---|
| 图片段 `first_line_indent=0` + 左右缩进 0 + 段前后 0 | 继承正文首行缩进，扫描件右移、右侧被裁 |
| 宽度取 **section 版心宽**（本项目 14.66cm），不硬编码 | 换模板/换页边距就溢出或留白过多 |
| 高度超 23cm 时按高反算宽 | 竖向扫描件铺满宽后 20.7cm 正好一页；给多了会溢到下一页留半页白 |
| **先插图、后删锚点段** | 先删段会让 `addnext` 失去参照，图全跑到文末 |

### 7.2 页数自校验（最好用的完整性判据）

> **无额外分页时：新页数 ≈ 原页数 + 插图张数。**

本项目实测：原模板 30 页 + 103 张 = 133 页，一页不差 → 证明每图各自占一页、无溢出。

换算不符的两种含义，看清再改：
- **新页数 < 预期** → 有图被挤进同一页（宽度/高度算小了，或段落间距把两张塞一页）；
- **新页数 > 预期** → 有图溢出留白（高度超版心）、或锚点段没删掉多占一页。

### 7.3 锚点选择的两个口径

- **占位符**（`（此处插入…）`）→ `drop_anchor: true`，插完删掉，成品里不留编辑痕迹；
- **正式条目标题**（`1、《证券期货相关业务评估资格证书》`）→ `drop_anchor: false`，
  证书紧跟自己的标题，评委翻到条目就能看到对应件。

**"其他资质"类不要全堆在末尾**。模板列了 5 个条目，就按 5 个条目分别插，
每条证书紧跟自己的标题（本项目 3+1+1+1+3 张分挂 5 条），比一串图堆在"（此处插入上述资质证书）"
后面可读性高得多——评委按条目找件，找不到就算缺件。

---

## 7. 整册"换图"：删干净再按序重建（2026-11-04 某国企单位，连错两次）

需求形态：业绩证明区里某几份合同的截图**带了标书自己的章节标题**（"6、粤芯半导体…"），
要换成历史投标文件里那份**无标题的独立合同图**。

### 7.1 第一步：从历史 docx 取"无标题原件"

标书 PDF 里按页切出来的图，顶上必然带着原标书的章节标题行。**不要试图裁掉标题**
（裁多裁少都不可控），直接去历史 docx 取——那里的合同是**独立图片对象**，天然没标题。

```python
# 锚点 = 合同前的业绩编号标题，取到下一个编号标题之前
anchors = []   # [(tag, body_index)]
for i, el in enumerate(kids):
    if el.tag != qn('w:p'): continue
    tx = ''.join(x.text or '' for x in el.iter(qn('w:t'))).strip()
    if '粤芯半导体' in tx and len(tx) < 200:
        anchors.append(('p5', i))
```

判据：历史 docx 的合同图**宽度稳定**（本例 1267×1793 / 1587×2245），
而 PDF 切图的尺寸随排版浮动。看到尺寸整齐划一，就说明拿到的是原件。

### 7.2 第二步：换图必须"清空 → 按序新建"

**这是踩了两次的地方，务必照做**：

```python
# ✅ 正确：先删该业绩区间内所有图片段，再从锚点后逐个 addnext
for j in range(nxt - 1, start, -1):
    if kids[j].find('.//' + qn('w:drawing')) is not None:
        body.remove(kids[j])
prev = anchor
for fn in files:
    p = d.add_paragraph(); p.alignment = CENTER
    p.add_run().add_picture(fn, width=Cm(15.8), height=Cm(h))
    el = p._p; body.remove(el); prev.addnext(el); prev = el
```

**❌ 错误写法一（保留模板段换图）**：想着"留着模板段的 pPr 和尺寸设定，只换图片引用"——
模板段里的旧 `w:drawing` 没删净，结果**旧截图残留在最前面**，新图接在后面，
数量还对得上，肉眼不细看以为是替换成功了。

**❌ 错误写法二（删模板段）**：发现残留后删掉模板段，但新图第 1 页正是挂在模板段上的，
一删就**丢了第 1 页**（业绩5 的合同从第 2 页开始，页脚 "2/8" 露馅）。

### 7.3 第三步：验收看**显示尺寸**，不看数量

数量对得上完全没有意义（新旧图 +1/-1 抵消）。真正的判据是 `wp:extent`：

| | 旧带标题截图 | 新干净原件 |
|---|---|---|
| 显示宽度 | **12.4cm** | **15.5–15.6cm** |
| 显示高度 | 17.5cm | 22.0cm |

```python
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
for dr in el.iter(qn('w:drawing')):
    ext = dr.find('.//' + WP + 'extent')
    cx = int(ext.get('cx')) / 360000     # EMU → cm
```

**一行判定**：`cx < 14cm` 的老图就是没换掉。项目里所有业绩图统一 15.8cm 宽，
凡是窄于 14cm 的必然是历史遗留。

### 7.4 合同"完整"的判据

换完要确认新图是**整份合同**，不是片段：

- 首页页脚 `1/N` 与末页 `N/N` 的 N 一致；
- 末页必须是**签署页**（含盖章 + 签署日期），不是附件表；
- 合同附件（如《评估申报明细表》）属合同组成部分，**保留**（本例业绩6 的 9-10 张就是附表）；
- 签署页日期栏空白（只有甲方填了）要如实记录，别当成"齐全"。
