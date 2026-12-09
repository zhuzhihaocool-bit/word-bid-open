# markdown 整册生成工艺（2026-10 定稿，国网补充材料6件套项目沉淀）

> 适用场景：需要**新编**多份、长篇幅、格式统一的标书文档（补充材料、方案、承诺书等），
> 且没有现成格式母版，或母版结构与本次要求差异大（场景不同不能直接套改）时。
> 核心优势：内容与格式分离——先用 markdown 写内容（模型擅长、易 review），
> 再用 batch 一次性刷格式（确定性强），实测 6 份 4-26 页文档全流程 2 小时内完成。

## 一、四步流水线

```
1. 写 markdown 源文件（.workbuddy/tmp/md/N_xxx.md）
   └── 标题用 #/##/###/####，表格用 GFM 管道表，占位符用 〔IMG-xx〕 标记图片位置
2. officecli create → add / --type markdown --prop src=xx.md
   └── markdown 展开为原生 Word 元素（段落/标题/表格），样式来自内置 Heading/Normal
3. format_batch.py 生成 batch JSON → officecli batch 刷格式
   └── 标题/正文/表格三类分别统一：宋体、字号、缩进、行距、表头加粗
4. 插入图片（占位符段落）→ set section 页面设置 → validate
```

命令序列（每份文档）：

```bash
# 1) 生成（新文件 officecli 可靠；不要对已有文件做此操作）
OFFICECLI_NO_AUTO_RESIDENT=1 officecli create "<out.docx>"
OFFICECLI_NO_AUTO_RESIDENT=1 officecli add "<out.docx>" / --type markdown --prop src="<x.md>"

# 2) 格式刷（先分析后执行）
python scripts/format_batch.py --doc "<out.docx>" --out batch.json --signs "公司名|日期"
OFFICECLI_NO_AUTO_RESIDENT=1 officecli batch "<out.docx>" --input batch.json

# 3) 图片（占位符→插图→删除占位符run→居中）
OFFICECLI_NO_AUTO_RESIDENT=1 officecli add "<out.docx>" '/body/p[N]' --type picture \
    --prop src="<img.png>" --prop width=14.65cm --prop height=8.71cm
OFFICECLI_NO_AUTO_RESIDENT=1 officecli remove "<out.docx>" '/body/p[N]/r[1]'
OFFICECLI_NO_AUTO_RESIDENT=1 officecli set "<out.docx>" '/body/p[N]' --prop align=center --prop firstLineIndent=0pt

# 4) 页面设置 + 验证
OFFICECLI_NO_AUTO_RESIDENT=1 officecli set "<out.docx>" / \
    --prop pageWidth=21cm --prop pageHeight=29.7cm \
    --prop marginTop=2.54cm --prop marginLeft=2.54cm --prop marginRight=2.54cm --prop marginBottom=2.54cm
OFFICECLI_NO_AUTO_RESIDENT=1 officecli validate "<out.docx>"
```

## 二、格式约定（国网标书通用）

| 元素 | 格式 |
|---|---|
| 标题（Heading 1-4） | 宋体 12pt **加粗黑色**（默认 Heading 是蓝色 #2F5496，必须刷成黑色）、无首行缩进、1.5 倍行距、段前后 0 |
| 正文 | 宋体 12pt（小四）、首行缩进 2 字符（`firstLineChars=200`）、1.5 倍行距、黑色 |
| 表格 | 单元格宋体 10.5pt（五号）、表头行加粗、无首行缩进 |
| 落款（公司名+日期两行） | 右对齐、无缩进（--signs 参数传入） |

## 三、关键约束（全是踩过的坑）

### 3.1 batch 的原子性
`officecli batch` 一条失败**全部回滚**（返回 "atomic: no changes were applied"）。
先看汇总行的 `N succeeded / M failed`；有 failed 先修 batch JSON 再重跑，不要重跑半截。

### 3.2 表格格式必须写到 tc 级
- `tbl` 级不支持 font/size/bold（报 UNSUPPORTED props）
- `tr` 级不支持 bold
- 正确路径：`/body/tbl[N]/tr[R]/tc[C]` 逐格 set

### 3.3 标题颜色
markdown 展开的 Heading 使用 Word 内置样式，颜色为蓝色 #2F5496。
必须显式 `--prop color=#000000`，否则默认蓝色直接上标书。

### 3.4 保留 markdown 内联加粗
正文段落**不要传** `bold=false`——会覆盖掉 markdown 中 `**加粗**` 的内联格式。
只给标题传 `bold=true`；正文不传 bold 即保留原样（format_batch.py 已按此设计）。

### 3.5 图片插入三件套
1. markdown 中写占位符段落 `〔IMG-xx〕`（单独成段）
2. 插图片到该段：`add /body/p[N] --type picture --prop src=... --prop width=.. --prop height=..`
   （宽高必须带单位，裸数字被当 EMU 解释，图片会变"隐形"）
3. 删除占位符 run：`remove /body/p[N]/r[1]`（插图后占位符是 r[1]、图是 r[2]）
4. 段落居中：`set /body/p[N] --prop align=center --prop firstLineIndent=0pt`

### 3.6 重建优于局部修补
markdown 源保留在 `.workbuddy/tmp/md/`，任何内容修改的推荐路径是：
改 md → 重新 create+add+batch（全量重建，确定性最高）。
**局部修补仅用于**：重建成本过高（如含多图多表的 doc5），此时用
`officecli set <file> / --find "旧" --replace "新"`（全局替换，比 raw-set 安全）。

## 四、raw-set 受控操作（批量合并单元格等 batch 覆盖不到的场景）

需要双层表头合并（gridSpan/vMerge）等复杂表格结构时，用 raw-set 整表替换：

```bash
# 1) 用 Python 构造完整 <w:tbl> XML（含 tblPr/tblGrid/tr/tc）
# 2) 替换
OFFICECLI_NO_AUTO_RESIDENT=1 officecli raw-set "<out.docx>" /document \
    --xpath "//w:tbl[6]" --action replace --xml "$(cat tbl_new.xml)"
# 3) 立即 validate
```

**rPr 元素顺序铁律**（顺序错 → schema 报错 "unexpected child element"）：
```
rFonts → b → bCs → i → ... → sz → szCs
```
即加粗 `<w:b/>` 必须放在 `<w:sz>` **之前**。构造 XML 时务必按此排序。

其他 raw-set 动作语法：
```bash
# 给元素追加子元素
--xpath "//w:tbl[1]/w:tr[1]/w:tc[1]" --action append --xml '<w:gridSpan w:val="2"/>'
# 前置（用于给无 tcPr 的 tc 补 tcPr）
--xpath "//w:tbl[1]/w:tr[1]/w:tc[1]" --action prepend --xml '<w:tcPr>...</w:tcPr>'
# 删除元素
--xpath "//w:tbl[1]/w:tr[1]/w:tc[17]" --action remove
```

## 五、验证链（三层）

```bash
# 1) schema 层
OFFICECLI_NO_AUTO_RESIDENT=1 officecli validate "<out.docx>"
# 2) zip 级（占位符残留/空白/图片表格统计）
python scripts/validate_doc.py --doc "<out.docx>"
# 3) 视觉层（Word 转 PDF 后目检）
python scripts/batch_convert_pdf.py --files "<out.docx>"
# 用 pymupdf 渲染关键页为图片后 Read 目检
```

**残留扫描**：整批完成后扫描旧项目名/场景词（如"盛源/电科/4处/盘活/招租"），
确保没有上一版残留。可用 validate_doc.py 的 forbidden 机制。

## 六、实战记录（某项目编号 补充材料6件套）

| 步骤 | 结果 |
|---|---|
| 6 份 md 源撰写 | 对项目的理解(6页) / 工作规划描述(7页) / 履约能力(4页) / 服务承诺(4页) / 技术评分支撑材料(26页含4图8表) / 技术规范书响应(4页) |
| format_batch batch 条数 | 单份 46~1017 条（doc5 最大） |
| 总耗时 | 初版 6 份约 1.5 小时 + 深度升级 1.5 小时 |
| 一次通过率 | batch 全绿（分次执行，单次 0 failed） |

**经验教训**：
- "待补充"三字是 validate_doc.py 的占位符检测关键词；行文用"等待委托方提供资料"避免误报
- 章节编号要全局一致（如 5.2.4 的子节用 5.2.4.x 还是独立序号），改一处要全文核对引用
- 中文引号（""）优先于 ASCII 直引号（"），批量替换用 Python 而非手工
