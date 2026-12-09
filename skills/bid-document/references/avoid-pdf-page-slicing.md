# 从别的标书里搬证明页：别切 PDF 页，去 Word 取原图

> 沉淀于 2026-11-04 某国企单位。事故形态：业绩证明区的合同截图顶上带着原标书的
> 章节标题（"6、粤芯半导体技术股份有限公司拟增资扩股…"），用户一眼看出
> "这不是合同原件，是从 PDF 里截出来的"。

## 一、问题本质

把一份历史标书 PDF 按页切图塞进新标书，会带进**原标书的页面元素**：

| 带进来的东西 | 后果 |
|---|---|
| 章节标题行（"6、粤芯半导体…"） | 评委一眼看出是二手材料，且与本节标题重复 |
| 页眉页脚、页码 | 页码与新标书的页码体系打架 |
| 页面边距空白 | 图片四周一圈白，占版面不美观 |
| 二次压缩 | 扫描件再压一次，公章和编号发糊 |

**根本原因**：PDF 页面 = 内容 + 排版，切页 = 连排版一起切走。

## 二、正确做法：去历史 docx 取内嵌原图

历史投标文件的 **docx** 里，那些合同/证书/证照本身就是**独立的图片对象**
（`word/media/imageNNN.jpeg`），天然不含页面排版元素。取出来就是干净的。

```python
from docx import Document
from docx.oxml.ns import qn

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'

d = Document(历史标书.docx)
body = d.element.body
kids = list(body)

# 1) 找锚点：合同前的业绩编号标题
start = None
for i, el in enumerate(kids):
    if el.tag != qn('w:p'):
        continue
    tx = ''.join(x.text or '' for x in el.iter(qn('w:t'))).strip()
    if '粤芯半导体' in tx and len(tx) < 200 and tx[0].isdigit():
        start = i
        break

# 2) 找边界：下一个业绩编号标题
def is_heading(el):
    if el.tag != qn('w:p'):
        return False
    tx = ''.join(x.text or '' for x in el.iter(qn('w:t'))).strip()
    return bool(tx) and len(tx) < 200 and tx[0].isdigit() and '、' in tx[:4]

end = next((j for j in range(start+1, len(kids)) if is_heading(kids[j])), len(kids))

# 3) 取区间内全部图（跳过标题段本身）
for j in range(start+1, end):
    for blip in kids[j].iter(A):
        rid = blip.get(R)
        if not rid:
            continue
        part = d.part.related_parts[rid]      # ← 原件二进制，零损失
        open('out_%02d%s' % (n, os.path.splitext(str(part.partname))[1]), 'wb').write(part.blob)
```

### 怎么确认拿到的是原件不是切图

**看尺寸是否整齐划一**：

| 来源 | 典型尺寸 | 特征 |
|---|---|---|
| docx 内嵌原图 | 1267×1793、1587×2245、3508×2480 | **同批完全一致**（同一台扫描仪、同一设定） |
| PDF 切图 | 1241×1755、1490×2106… | 随排版浮动，高矮不一 |

同批图片尺寸一模一样 → 原件；尺寸参差 → 切图。

## 三、换图时的两条死规矩

完整做法（含"清空→重建"、"验收看显示尺寸"）见
`asset-extraction-from-word.md` §7。这里只强调最容易错的：

1. **不能"保留模板段换图"**——旧 `w:drawing` 删不净会残留，数量还对得上，极难发现。
2. **不能直接删模板段**——新图第 1 页往往就挂在模板段上，一删就丢首页。
   唯一正确姿势：**删干净该区间全部图片段 → 从锚点后逐个 `addnext` 新建**。

## 四、什么情况下才允许用 PDF 渲染

只有一种：**Word 源确实不存在**（对方只给了 PDF 扫描件）。此时：

- 必须**整页渲染**（`dpi=250`），不要裁切——裁切边界不可控；
- 渲染后按宽高比验一遍：A4 应为 `0.71:1`，落在 1.0–1.4 的多半是裁切件；
- 若切出来的页仍带页眉页脚，用 `clean_pdf_text` 先审计再清（**日期类字段必须保留**）。

## 五、一句话检查表

- [ ] 图里有没有不属于合同正文的标题行/页眉/页码？
- [ ] 同批图尺寸是否整齐划一（原件特征）？
- [ ] 首页页脚 `1/N` 与末页 `N/N` 的 N 是否一致（整份，不是片段）？
- [ ] 末页是签署页（红章+日期）而不是附件表？
- [ ] 显示宽度是否为全册统一值（15.8cm），而非残留的窄尺寸？
