# 文档修复经验与项目实战模板

> 本文件内容自 SKILL.md「十、十一、十二」三节迁入（2026-10-13 瘦身重构），内容保持原文。
> SKILL.md 只保留路由；修复细节、项目复盘、竞聘书模板以本文件为准。

## 一、项目实战经验总结（总工会2025绩效评价项目）

> **完整错误汇总**：`references/common-mistakes.md`

### 1.1 项目基本情况
- 项目：天津市总工会2025年度绩效评价服务项目
- 投标人：某某资产评估土地房地产估价有限公司
- 工作模式：主线程总控 + 多个子智能体并行处理独立任务

### 1.2 核心经验教训
1. **officecli + Word COM 是最佳组合**：officecli 做结构查看和简单修改，Word COM 做内容合并和图片复制
2. **禁止 Python 直接改 docx**：python-docx/openpyxl 改完保存后 Word 打开弹 VBA 错误
3. **独立文件再合并**：方案/业绩等大块内容先独立写成 .docx，再用 Word COM Copy+Paste 合并到主文件
4. **格式为王**：在投标文件编制中，格式正确 ≥ 内容正确。格式包括字体、字号、对齐、缩进、行距、加粗等，都与原文保持一致
5. **不确定就问**：不要猜测用户意图（如"附件1"要不要设标题 → 问用户确认规则）
6. **页码从附件1开始** = 附件1是第1页，前面不编页码
7. **落款日期 = 开标日期**：不是当前日期，不是提交日期

### 1.3 工具链最佳实践（经项目验证）

```
招标文件分析 → officecli view text + query table
     ↓
投标文件填写 → officecli batch（文字/表格）；下划线空白 → scripts/fill_blanks.py
     ↓
方案/业绩撰写 → AI 生成 + officecli create/add 保存为独立 .docx
     ↓
内容合并 → Word COM Copy+Paste（脚本：scripts/merge-docx.ps1）
     ↓
图片插入 → Word COM Copy+Paste（跨文件复制）
     ↓
样式/格式 → officecli batch
     ↓
目录生成 → scripts/setup-toc.ps1
     ↓
验证交付 → scripts/validate_doc.py + scripts/validate-bid.ps1 → 人工确认
```

### 1.4 工具选择决策树

| 操作 | 首选工具 | 备选 | 禁止 |
|------|---------|------|------|
| 下划线空白填充 | **scripts/fill_blanks.py**（先 dry-run） | edsdk 手工精确范围 | officecli 全局 find/replace（静默失败）、python XML 拼接 |
| 文字内容写入 | officecli batch | — | Python XML 拼接 |
| 表格创建 | officecli batch | — | Python XML 拼接 |
| 图片跨文件提取 | Word COM Copy+Paste | officecli add image | Python XML 拼接 |
| 样式/格式设置 | officecli batch | — | Python 字符串替换 |
| XML/ZIP 修复 | Python 字符串替换 | — | ElementTree / lxml |
| 合并多个 .docx | Word COM（scripts/merge-docx.ps1） | — | python-docx |
| 交付前校验 | scripts/validate_doc.py（zip级）+ scripts/validate-bid.ps1（officecli层） | — | 只看 view text |

### 1.5 本次项目的遗留问题（2025-07-29 更新）

1. ~~封面不完整~~ → **已修复**：通过 officecli batch 在 index 0 位置插入封面段落，注意逆向顺序添加
2. **资质图片不全** — 13张提取图片中仅11张插入，建议后续改用 Word COM 逐张复制
3. **图片显示依赖 XML 修复** — 当前图片显示依赖于手写的 WPML drawing XML，非 officecli 原生支持
4. **整体格式未达理想状态** — 标题字体/字号、表格样式、段前段后间距等仍有偏差

---

## 二、文档修复经验（XML/ZIP 级别问题）

### 2.1 Word 无法打开文件（最常见的致命错误）

当 Word 报"Word在试图打开文件时遇到错误"，优先检查以下三项：

#### 根因 #1：[Content_Types].xml 的 Default Extension 错误

**症状**：Word 弹"遇到错误"对话框，但 officecli 能读文本。

**原因**：`[Content_Types].xml` 中 `.xml` Extension 的 Default ContentType 被错误设为 `document.main+xml`。

**修复**：
```xml
<!-- 错误 -->
<Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" />

<!-- 正确 -->
<Default Extension="xml" ContentType="application/xml" />
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" />
```

#### 根因 #2：ElementTree 改 namespace 前缀

**症状**：图片占位符显示但不渲染，Word 行为异常。

**原因**：Python `xml.etree.ElementTree` 写入 XML 时会自动重命名 namespace 前缀（`w14:paraId` → `ns1:paraId`）。

**修复**：用纯字符串操作（`str.replace`）处理 XML，不要用 ElementTree。

#### 根因 #3：ZIP 压缩方式不匹配

**症状**：文件大小看起来正常但 Word 无法打开。

**原因**：`_rels/.rels` 被 ZIP_DEFLATED 压缩。

**修复**：`_rels/.rels` 必须用 `ZIP_STORED`（不压缩）写入。

### 2.2 图片显示占位符但不显示实际图片

**最常见原因**：`[Content_Types].xml` 缺少图片格式声明或 Default Extension 配置错误。

**检查清单**：
- `[Content_Types].xml` 包含 `<Default Extension="jpeg" ContentType="image/jpeg"/>`
- `[Content_Types].xml` 包含 `<Default Extension="png" ContentType="image/png"/>`
- 图片文件在 `word/media/` 目录下
- `word/_rels/document.xml.rels` 有正确的 `rId` 映射
- `document.xml` 中的 `<a:blip r:embed="rIdN"/>` 与 rels 匹配

### 2.3 officecli validate 报 schema ordering 假阳性

**症状**：validate 报 `pageBreakBefore`、`spacing`、`pgNumType` 等"unexpected child element"错误，但 Word 能正常打开。

**原因**：officecli 用 Strict Schema 校验，Word 用 Transitional Schema 校验。这些元素在 Transitional 下合法但 Strict 下顺序有要求。

**消除办法**（非必须，但清理后 validate 更干净）：
- `sectPr` 内：`pgNumType` 移到 `docGrid` 之前
- `pPr` 内：`pageBreakBefore` 移到 `spacing` 之前
- 全部用字符串替换完成，不用 XML 库

### 2.4 Python 修复 docx 的标准模板

```python
import zipfile, shutil, os

def fix_docx(path):
    z = zipfile.ZipFile(path, "r")
    entries = []
    for name in z.namelist():
        data = z.read(name)
        if name == "[Content_Types].xml":
            # 确保 Default xml -> application/xml
            # 确保 Override document.xml -> document.main+xml
            data = fix_content_types(data)
        elif name == "word/document.xml":
            # 纯字符串替换修复命名空间和元素顺序
            doc = data.decode("utf-8-sig")
            doc = doc.replace("ns1:paraId", "w14:paraId")  # 修复前缀
            data = doc.encode("utf-8")
        entries.append((name, data))
    z.close()

    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries:
            ct = zipfile.ZIP_STORED if name == "_rels/.rels" else zipfile.ZIP_DEFLATED
            zout.writestr(name, data, ct)
    os.replace(tmp, path)
```

---

## 三、竞聘书项目内容模板（可直接复用）

### 3.1 封面标准格式

**封面页独立、不编页码**，结构如下（用 officecli batch 逆向插入）：

```json
// 封面 batch JSON（注意：index 0 逆向添加，最后添加的在最上面）
[
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"竞聘书","bold":true,"size":"26pt","font.ea":"宋体"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"项目名称：XXX","bold":true,"size":"14pt","font.ea":"宋体"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"采购人：XXX","size":"14pt","font.ea":"宋体"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"供应商：XXX有限公司","size":"14pt","font.ea":"宋体"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"set","path":"/body/p[1]","props":{"align":"center","size":"14pt","font.ea":"宋体"}}
]
```

**重要提示**：
- 日期段落通常已存在（paraId=00100000），只需 `set` 格式
- 封面后必须跟 `<w:pageBreakBefore />` 的分页空段落
- `index:0` 逆向添加意味着：第一个 JSON 项在最底部，最后一个在最顶部

### 3.2 正文五章结构模板

```
封面（独立页，无页码）
目录（独立页，TOC 字段自动生成）
一、中介机构企业法人营业执照和执业资质证书复印件 ← Heading1
  1.1 资质索引对照表                           ← Heading2
  1.2 资产评估资质                              ← Heading2
  1.3 房地产估价资质                            ← Heading2
  1.4 土地估价资质                              ← Heading2
  1.5 证券期货相关业务评估资格                   ← Heading2
  1.6 探矿权与采矿权评估资格                     ← Heading2
  1.7 其他资质                                  ← Heading2
二、工作方案                                    ← Heading1
  2.1 公司概况                                  ← Heading2
    2.1.1 企业基本情况介绍                       ← Heading3
    2.1.2 法定代表人简介                         ← Heading3
    2.1.3 行业地位与荣誉                         ← Heading3
  2.2 相关工作业绩                              ← Heading2
  2.3 项目理解与整体实施方案                     ← Heading2
  2.4 评估技术路线                              ← Heading2
  2.5 质量控制体系                              ← Heading2
  2.6 工作进度计划                              ← Heading2
  2.7 人员配备                                  ← Heading2
  2.8 人员保密管理方案                          ← Heading2
  2.9 增值服务                                  ← Heading2
三、收费依据及报价                               ← Heading1
  3.1 报价一览表                                ← Heading2
  3.2 费用构成说明                              ← Heading2
  3.3 收费依据                                  ← Heading2
  3.4 报价有效期声明                            ← Heading2
四、工作计划表                                   ← Heading1
  4.1 项目总计划                                ← Heading2
  4.2 各阶段交付物说明                          ← Heading2
五、其他优惠条款及关联关系说明                    ← Heading1
  5.1 其他优惠条款                              ← Heading2
  5.2 关联关系说明                              ← Heading2
```

### 3.3 资质证书图片清单（本次项目实例）

| 图片文件 | 证书名称 | 源文件 | 格式 |
|---------|---------|--------|------|
| 营业执照_1.png | 营业执照（正本） | 长城投标文件 | PNG |
| 资产评估资格_1.jpeg | 资产评估备案公告 | 长城投标文件 | JPEG |
| 房地产估价_1.jpeg | 房地产估价机构备案证书 | 长城投标文件 | JPEG |
| 房地产估价_2.jpeg | 房地产估价机构备案证书 | 长城投标文件 | JPEG |
| 土地估价_1.jpeg | 土地估价机构备案函 | 天津银行投标文件 | JPEG |
| 证券期货_1.jpeg | 证券期货业务评估资格证书 | 长城投标文件 | JPEG |
| 探矿权采矿权_1.png | 矿业权评估资格证书 | 天津银行投标文件 | PNG |
| 探矿权采矿权_2.jpeg | 矿业权评估资格证书 | 长城投标文件 | JPEG |
| 军工涉密_1.jpeg | 军工涉密备案证书 | 长城投标文件 | JPEG |
| ISO9001质量管理体系认证证书.jpeg | ISO9001 | 长城投标文件 | JPEG |
| ISO14001环境管理体系认证证书.png | ISO14001 | 长城投标文件 | PNG |
| ISO45001职业健康管理体系认证证书.png | ISO45001 | 长城投标文件 | PNG |

**提取方法**：`Python zipfile` 从参考文件 `word/media/` 逐张提取二进制，确认对应关系后插入目标文档。

### 3.4 报价表格式模板

| 序号 | 费用项目 | 金额（人民币元） |
|------|---------|----------------|
| 1 | 评估服务费 | ¥80,000 |
| 2 | 大写金额 | 捌万元整 |
| 3 | 增值税税率 | 6% |
| 4 | 报价有效期 | 自报价之日起90日 |

报价后续应跟：费用构成说明、收费依据文件、**落款（公司全称 + 日期）**。

### 3.4b 「报价依据和计算方法」章节：非招标方式的高频漏项（2026-11-27 某项目农商行谈判实测）

**背景**：竞争性谈判/竞争性磋商/比选这类**非招标采购方式**，常在"响应文件组成"里明文要求
**"报价依据和计算方法"**（有的写成"报价说明""计价依据"）。而甲方给的响应文件模板里**往往没有这一章**——
照模板填就等于漏项，评委直接判"内容不全"。

**开工动作**：拿到谈判/磋商/比选文件，先在"响应文件的组成"和"报价要求"两节检索
`报价依据 / 计算方法 / 计价 / 构成明细 / 费用说明`，命中即补章，不要等。

**该章三段式结构（已实测可用）**：

```
三、报价依据和计算方法
（一）报价依据
  1. 采购文件第 X 条（最高限价/控制价）
  2. 收费标准文件（如《资产评估收费管理办法》/中评协收费标准），列文号与计费方式
  3. 本项目实际情况（工作量、人日、地域、时限）
（二）计算方法
  按"人工 + 差旅 + 资料杂费 + 税金"分项测算，列表：
  | 构成项 | 计算口径 | 金额（元） |
  | 人工费 | N 人 × M 人日 × 单价 | 68,000.00 |
  | 差旅费 | 按实估算 | 16,000.00 |
  | 资料杂费 | 按项估算 | 10,339.62 |
  | 税金 | 不含税价 × 6% | 5,660.38 |
  | 合计（含税） | — | 100,000.00 |
（三）其他说明
  总价包干、含差旅、含税；不含…（明确排除项）
```

**三条易错点**：

1. **未税 / 税额 / 含税三个数必须自洽**：`税额 = 未税 × 税率`、`含税 = 未税 + 税额`，
   且与报价一览表的三个格**逐位对得上**。实测口径：含税 100,000.00 → 未税 94,339.62、税额 5,660.38（6%）。
2. **报价书原句填空会撞字**：模板常写「人民币　（大写）　元的总价（含税），（RMB （小写） 元）」——
   只填"壹拾万元整"会变成"…**整**元的总价"（重复"元"）。
   处理：**整句重写**为「人民币（大写）壹拾万元整（RMB¥100,000.00），为含税总价……」，
   两处金额**保留下划线**供盖章确认。
3. **费用拆分要能自圆其说**：倒推出来的构成（如按 10 万倒推人工约 60 人日）须与实际投入匹配，
   **不吻合就改表**，别硬凑——评委可能追问人日与工作量。倒推的构成须标为"待用户确认"交回。

**排版**：该章标题设 `pageBreakBefore` 独立起页；（二）的计算表上方引导句设 `keepNext`，
让"具体构成如下"与表格不被分页拆开。

### 3.4c python-docx 按文字定位段落：必须先排除目录

按文字找段落插 `pageBreakBefore` / `keepNext` 时，**目录里的条目会先被命中**（目录文本与标题文本相同）。
一旦改到目录条目，Word 刷目录时会被重建，**改动静默丢失**（本次一度把分页属性加到目录行，白改一轮）。

```python
for p in doc.paragraphs:
    if p.style.name.lower().startswith('toc'):   # ★必须先跳过
        continue
    if p.text.strip() == target_text:
        ...
```

更稳的做法：取**最后一个**匹配（目录在前、正文在后），见 `toc-field-traps-and-signature-blanks.md` 4.2。


### 3.5 封面修复实录（2025-07-29）

**问题**：多次格式修复脚本将封面标题/项目名/采购人/供应商全部清除，只剩日期。
**修复**：12 步 officecli batch 逆向插入 + 冗余段落清理 + 日期格式修正。
**关键教训**：封面单独文件管理，不要放在正文框架中一起修复格式。
