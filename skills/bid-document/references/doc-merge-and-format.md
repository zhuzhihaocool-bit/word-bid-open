# 文档合并、域插入与图片处理

## 多docx合并（officecli 优先，Word COM 保真兜底）

涉及 Office 文件时先用 `officecli` 读取结构、定位锚点、执行可验证的批量修改。只有跨文件格式、图片关系或 Word 域无法由 `officecli` 保留时，才使用 Word COM；`python-docx`、`docxcompose` 和 `lxml` 仅作为已获授权的兼容或故障恢复手段，并在保存后重新验证。

```bash
pip install docxcompose
```

流程（实测可靠）：
1. python-docx 打开主文件，按标题文本定位并**删除旧占位章节**（收集 body 子元素列表，remove 区间）；
2. 源文件预处理（如人员册删封面+目录：remove body 前29个元素）；
3. `Composer(master).append(子文件1/2/3)` —— 追加到文末；
4. lxml 把人员块**移动**到正确位置（如附件4新增"（九）"标题之后、附件5之前）：先 `children=list(body)` 记索引，逐个 `body.remove(el); 目标元素.addprevious(el)`；
5. ⚠️ lxml 元素代理 `id()` 不可靠（同一元素两次访问代理不同），**判断锚点用"顶层索引+树位置回溯"或临时属性**，不要用 id() 集合。

## 域插入（评分索引页码 + 总目录）

书签（插在标题段落）：
```xml
<w:bookmarkStart w:id="100" w:name="bm_yj11"/>
...段落内容...
<w:bookmarkEnd w:id="100"/>
```
PAGEREF（页码单元格，先清空原段落）：
```xml
<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText xml:space="preserve"> PAGEREF bm_yj11 \h </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>0</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
```
总目录（插在"投标文件总目录"标题后）：
```xml
<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>
<w:r><w:instrText xml:space="preserve"> TOC \o "1-2" \h \z \u </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>【打开后Ctrl+A→F9更新域生成】</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
```
⚠️ 跨脚本分步操作时，域插入必须与保存同进程完成——曾出现"打印了插入日志但保存文件里没有域"的事故，插入后**立即重新打开文件 count 校验**。

## 图片批处理（证明材料图册，多为旧式VML `<w:pict w14:anchorId=...>`）

- 解析：`body.iter('{v-ns}pict')` → `v:shape@style` 里的 `width:Xpt;height:Ypt`，`v:imagedata@r:id` → rels → media 文件；
- 横向图（像素宽>高）左旋90°：`im.transpose(Image.ROTATE_90)`，保存后**同步交换 XML 的 width/height**；
- 尺寸策略：独立图片段落铺满正文区（A4减边距≈414.9×697.9pt，`scale=min(MAX_W/w,MAX_H/h)`）；紧跟文字段的**段落内第一张图**缩至高340pt(12cm)给文字留空间——注意一个段落可能嵌多张图（5-9张），"每段第一张"≠"每张图"；
- ⚠️ PIL 旋转保存 JPEG 用 `quality=90` 保清晰度；只对横图重存，纵图不动。

## ★用 draw.io 命令行重绘架构图/流程图（2026-10-26 定型，优于手搓 matplotlib）

方案里的组织架构图、流程图、体系框图，**改文字时不要重画**——找历史 `.drawio` 源文件改 value 再重出图，版式/线型/字号完全一致。

### 定位与导出
- **draw.io 路径不在 Program Files**：`C:\Users\<用户>\AppData\Local\Programs\draw.io\draw.io.exe`
  （`which drawio` / `/c/Program Files/` 都找不到；用 PowerShell 探测 `$env:LOCALAPPDATA\Programs\draw.io\`）
- **导出命令**（PowerShell）：
  ```powershell
  & "C:\Users\<用户>\AppData\Local\Programs\draw.io\draw.io.exe" -x -f png -s 4 -b 0 -o "out.png" "in.drawio"
  ```
- **三个坑**：
  1. **导出是异步的**——命令返回时文件可能还没生成，必须 `Start-Sleep -Seconds 8` 再检查，否则误判失败；
  2. 首次跑可能失败，加 `--no-sandbox` 后可成功；
  3. `-s` 要与原图 scale 对齐：算出 `原图像素宽 / drawio pageWidth`，本例 1761/440 = 4.00，故用 `-s 4`。
- **可选参数**：`--theme light` 保证浅色（投标文件不印深色底）、`-t` 透明背景、`--width/--height` 适配尺寸。

### 改 drawio 源文件的要点
- 节点文字在 `mxCell@value`，是 **HTML 转义**的（`&lt;b&gt;`=加粗、`&lt;br&gt;`=换行），改文字时保持转义格式；
- 加行导致框装不下时：**同时加高 height 并上移 y**，保持底边对齐（只加高会往下长出格线）；
- ⚠️ **连线穿过文字**：draw.io 的文本标签不自动避让连线。解法是给标签加 `labelBackgroundColor=#FFFFFF`（白底遮挡），必要时配合略增 height/width。实测"占编 11 人"被上方下来的竖线横穿，加白底后干净。
- 改完必须**回读核对关键词**（`grep` 旧数字是否已清零），再导出目检。

### 插回 Word 的尺寸纪律
- 用 `add_picture(path, width=Pt(x), height=Pt(y))`，**宽高按原图比例算**，不要凭感觉给；
- 读原图显示尺寸：读 VML `v:shape@style` 的 `width:XXXpt;height:YYYpt`，**不要读 `extent cx/cy`**（EMU 值，会得出 2950845 这种天文数字）；
- 图太大导致与引导句分页时，可等比缩小，但**字会跟着小**——打印后小于 ~6pt 就不清晰，宁可让图独占一页（与前后文分页是可接受的版式，不是缺陷）。

## ★图片长宽比铁律（套尺寸前必做）

**给图片指定宽高前，先算源图长宽比**：`比例 = 像素宽 / 像素高`，与目标框比例比对，**差 >10% 必然变形**。

- 实测事故：证书图源图是**整体旋转 90° 的竖版**（934×1324，比例 0.705），套了横版框（356.5×261.3，比例 1.364）→ 图被压扁。
- **正确处置顺序**：① 比比例 → ② 比例差大先**转正/裁切**（`PIL rotate(-90, expand=True)`）→ ③ 再按目标框尺寸插入。
- 不要靠"拉伸"去凑框——评委一眼看出变形，比尺寸不一致更难看。
- 同册同类材料（如各人证书页）应**统一尺寸**：以第一个正确的那页为基准，量出它的 `width:Xpt;height:Ypt`，其余照抄。

## 标题样式（导航窗格可见层级）

用内置 `Heading 1~4` 样式（自带 outlineLvl，导航窗格/目录可识别），再定制外观：
```python
st = doc.styles['Heading 2']
st.font.name='Times New Roman'; st.element.rPr.rFonts.set(qn('w:eastAsia'),'黑体')
st.font.size=Pt(16); st.font.bold=True; st.font.color.rgb=RGBColor(0,0,0)
```
⚠️ 直接用 run 加粗+字号（不用样式）会导致导航窗格看不到层级——用户会退回重做。

## 正文格式

首行缩进 `first_line_indent=Pt(24)`、`line_spacing=1.5`、`space_before/after=0`、`alignment=JUSTIFY`；法规条文分条编号各自成段。
