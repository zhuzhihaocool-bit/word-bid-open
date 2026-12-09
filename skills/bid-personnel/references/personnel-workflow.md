# 人员信息汇总编制 - 完整工作流

按顺序执行；任何一步失败先定位原因，不要盲目重试。硬性约定：**Office 文档一律用 officecli**（项目 AGENTS.md 强制），禁止 python-docx/openpyxl 等库编辑文档；**不要通过查看图片验收成果**，一律做结构/文本校验。

## 0. 人员评分预检

装配文档前先建立《人员评分预检表》：

| 姓名 | 学历 | 从业年限 | 证书/会员类型 | 社保单位 | 是否符合 | 预计得分 | 风险 |
|---|---|---:|---|---|---:|---|---|
| 示例 | 本科 | 8年 | 资产评估师（正式）+房地产估价师 | 投标人 | 是 | 4 | 无 |

核对规则：

- 按招标文件原词识别证书类别，不自行合并名称。
- 一人多证且评分允许时分别计分。
- 最低从业年限是硬门槛时，任一成员不满足都可能使该项无效。
- “资产评估师登记卡”要区分正式执业会员和见习执业会员；从严评审时优先使用正式会员。
- 个人社保明细中的缴纳单位必须为投标人或其分公司。
- 候选人不足或存在最坏扣分情形时，先报告用户补充或替换，不直接进入排版。

## 1. 任务形态识别

典型需求："补充人员信息汇总中每个人员的信息"、"每人简历+资产评估师证书+房地产估价师证书+社保文件+协会截图"。

输入文件（本项目实践）：
- 目标文件：`人员信息汇总.docx` —— 每人一个标题（如 `5) 张华`），标题下需补：简历表 + 登记卡大图 + 房估证书大图 + 协会截图 + 社保图片。
- 源文件1：`002-01-01资产评估师登记卡（...）.docx` —— 每人：1张登记卡大图(~6.02×8.52cm竖版) + 2张身份证小图(忽略)。
- 源文件2：`002-02-01房地产估价师证书（...）.docx` —— 每人：1张房估证书大图(~6.02×4.3cm横版) + 2张身份证小图(忽略)。
- 社保目录：`评估师JPG\姓名0000.jpg` —— 每人社保缴费证明截图。

评分场景还应有以下材料或明确来源：

- 身份证正反面。
- 学历证书。
- 从业年限承诺书。
- 对应执业资格证书/登记卡。
- 招标要求期间的社保证明。

## 2. 开始前：先备份 + 提取源文件图片

```
Copy-Item "人员信息汇总.docx" "人员信息汇总_备份_YYYYMMDD.docx"
python <CODEX_HOME>/skills/bid-personnel/scripts/extract_docx_media.py "002-01-01...docx" "证书图片\登记卡_media"
python <CODEX_HOME>/skills/bid-personnel/scripts/extract_docx_media.py "002-02-01...docx" "证书图片\房估_media"
```
（本技能 scripts/extract_docx_media.py 提供，只读zip提取图片）

建立"人名→图片"映射：解析源文档 document.xml（zipfile 只读），按 heading 5 段落后跟随的图片 relId→media 文件名 建立映射（注意：个别人的图片嵌在标题段落自身内，需把标题段落内的图片也归到该人名）。

## 3. 协会数据提取（截图 + 文本）

运行 `scripts/extract_association.py`：
```
python scripts/extract_association.py --names 张华 李四 --org "某某资产评估土地房地产估价有限公司" --output <输出目录>
```
- 输出：每人 `资产评估师_姓名.png` 截图 + `association_data.json`（含 学历/所学专业/职称/执业年限/执业经历/会员编号 全文）。
- 简历表需要的字段来源：学历、执业年限(从事专业年限)、聘任时间=在目标机构执业经历起始年、职业资格(按登记卡/房估文件实际证书)。
- **出生年月协会不显示**，用步骤4的身份证OCR。
- **离司核查**：详情页"所在机构"必须含目标机构；若人员已转出（如"现登记于其他公司"），不可使用——先与用户确认。

## 4. 身份证OCR取出生年月

```
python scripts/ocr_idcard.py <身份证正面图片...> --rotate90 <竖版图片...>
```
- 从登记卡/房估源文件提取的身份证小图（忽略其用于插入，但用于取出生年月）。
- 输出 `ocr_texts.json`，解析"出生 XXXX年X月X日"格式。
- 常见坑：竖版身份证需 `--rotate90`；Windows OCR 对中文路径失败（脚本已自动复制到ASCII临时目录）。

## 5. 简历表装配（officecli）

### 5.1 克隆现成表格模板（关键技法）
已完成人员的6行简历表是现成模板（如李四的表），**不要从零建表**：
```
officecli add "人员信息汇总.docx" /body --type table --from "/body/tbl[4]" --after "/body/p[@paraId=<标题paraId>]" --json
```
- 克隆保留全部格式：11列网格、合并单元格、vmerge、宋体、边框。
- 每人处理顺序必须按文档顺序，新表索引即 tbl[5]、tbl[6]…（模板 tbl[4] 不动）。

### 5.2 单元格设值（batch 一次提交）
```
[{"command":"set","path":"/body/tbl[N]/tr[1]/tc[2]","props":{"text":"姓名"}}, ...]
```
- tr1: tc2姓名 tc4出生年月 tc6学历 tc8毕业时间
- tr2: tc2职业资格 tc4从事专业年限 tc6联系方式
- tr3: tc6聘任时间
- tr5/tr6(+): 起止年限/单位全称/从事的工作内容/职务
- **⚠️ 职业资格单元格（tr2/tc2）模板含3个段落，set只改第一段**。设值后必须删除多余段落：
  `{"command":"remove","path":"/body/tbl[N]/tr[2]/tc[2]/p[3]"}` + `p[2]`，否则文字重复。

### 5.3 多段工作经历
有前单位经历的人（如庾某/段振强/某某/赵六），克隆 tr6 增加行：
```
officecli add "文件" "/body/tbl[N]" --type row --from "/body/tbl[N]/tr[6]"
```
新行落在 tr7/tr8，再 set 该行 tc1-4。

## 6. 图片插入（链式段落定位）

每张图一个居中段落，**用上一段落 paraId 链式定位，不要每次都 after 表格**（否则顺序颠倒）：
```
officecli add "文件" /body --type paragraph --after "/body/tbl[N]" --prop align=center   # 登记卡
officecli add "文件" /body --type paragraph --after "/body/p[@paraId=<上一段>]" --prop align=center  # 后续
officecli add "文件" "/body/p[@paraId=<段落>]" --type picture --prop src=<图路径> --prop width=14.7cm --prop height=20.8cm
```
- 标准尺寸：登记卡 14.7×20.8cm；房估 14.7×10.5cm；协会截图 14.7×9.2cm(1600×1000截图)；社保 14.7×15.8cm(1636×1758)。
- 顺序：登记卡 → 房估 → 协会截图 → 社保。

## 7. 人员增删替换与重编号

- 标题编号是**自动编号（numId）**，不是文字。插入/删除标题段落，后续自动重排。
- 新增人员标题：`officecli add "文件" /body --type paragraph --from "/body/p[@paraId=<某现有标题>]" --before "/body/p[@paraId=<后一标题>]"`，再 set 文字为纯姓名（**不要带编号**，编号自动生成）。
- 删除人员整节：batch 按 图片段落(paraId)→表格(tbl[N])→标题(paraId) 顺序 remove。
- 替换人员：删旧 + 插新（插到原位置）。
- **离司核查**：新候选人必须协会登记在当前机构 + 有社保图 + 有协会截图 + 双证（资产评估师+房估）且执业≥3年。

## 8. 格式调整（标题级别/分页/编号）

- **段前分页**：`officecli set "文件" "/body/p[@paraId=X]" --prop pageBreakBefore=true`
- **标题1→标题4**：先查 styles.xml 确定 styleId（本例 heading 1="1"、heading 4="41"，不是"4"！"4"是List Number 4）。`--prop style=41`。
- **⚠️ 改样式会丢自动编号**：heading 4 无 numId，需把 "1) 张华" 编号作为**文字**写回：`--prop text="1) 张华"`。
- **⚠️ 改样式会继承加粗斜体**：标题4默认 bold+italic，需在 run 上显式覆盖：
  `officecli set "文件" "/body/p[@paraId=X]/r[1]" --prop bold=false --prop italic=false --prop font=宋体 --prop size=14pt --prop color=000000`
  （officecli 显示仍会写"bold italic"是显示层把样式继承值合并了；验证以 run 的 `<w:b w:val="false"/><w:i w:val="false"/>` 为准）

## 9. 校验清单（交付前必做）

1. `officecli validate "文件" --json` → no errors。
2. `officecli view "文件" issues` → 0 问题。
3. `officecli view "文件" outline` → 标题数量=人数、表格数量、图片总数符合预期。
4. 逐人核对：标题→表格→图片顺序（annotated 视图），图片数量/尺寸与插入计划一致。
5. 抽查关键单元格文本（姓名/出生年月/职业资格/聘任时间/职务）无重复、无模板残留（如李四字样）。
6. 结构校验（脚本比对），不要目测图片。

## 10. 踩坑记录

| 坑 | 表现 | 解法 |
|---|---|---|
| 协会详情弹窗打不开 | evaluate click 无反应 | 必须 `ctx.expect_page` + 真实 `btn.click()` |
| 多段落单元格 set 只改首段 | 职业资格文字重复 | 删除 p[2]/p[3] 再 set |
| batch 中 add table 后 set 索引错 | 表格级联没建 | 按文档顺序逐人处理，索引固定 tbl[5..17] |
| 标题自动编号 | 增删后编号乱 | 靠 numId 自动重排，别手写编号 |
| 改标题样式丢编号/变斜体 | 编号消失、加粗斜体 | 编号写回文字 + run 显式 b/i=false |
| 中文路径OCR失败 | GetFileFromPathAsync 异常 | 复制到 ASCII 路径 |
| 竖版身份证识别差 | 字符乱 | 旋转90°+放大3倍 |
| 候选人已离司 | 协会机构不符 | 逐一核验所在机构，离司者不用（先问用户） |
| 缺社保图 | 图片缺失 | 检查 评估师JPG 目录是否有 姓名0000.jpg，没有先问用户 |
