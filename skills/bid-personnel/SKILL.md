---
name: bid-personnel
description: 投标人员资质材料与人员评分筛查全流程技能，涵盖候选人可用性核验、中国资产评估协会等网站人员查询截图、投标用人员信息汇总 Word 编制、人员资质截图 Word 组装。当用户要求批量查询并截图评估师/注册会计师/房地产估价师/建造师人员信息、核对正式/见习会员与社保单位、按一人多证测算人员得分、编制人员信息汇总、补充每人身份证+学历+社保+年限承诺书+执业证书、把证书大图和身份证小图插入人员资质截图 Word、增删替换人员或调整人员文档格式时触发。不适用于：需要新登录/注册或绕过登录墙/CAPTCHA 的任务、非人员类资质材料编制、纯证书图片管理。
---

# 投标人员资质材料技能

## 概述

本技能把投标人员资质材料的三块工作合并为一条完整流程：

0. **人员评分筛查**：先判断候选人的证书、资格、社保和年限能否满足评分条件。
1. **协会人员截图**：在中国资产评估协会等网站批量查询人员，验证所在机构，截图并生成报告。
2. **人员信息汇总 Word**：每人 = 简历表 + 资产评估师登记卡大图 + 房地产估价师证书大图 + 社保缴费证明 + 协会截图。
3. **人员资质截图 Word 组装**：把登记卡/证书源文件中的证书大图和身份证小图插入"人员资质截图"Word 对应人名下方。

典型流水线：先按评分规则筛人，再查协会材料和社保，最后按交付物类型选择"人员信息汇总"或"人员资质截图 Word 组装"。

## 路由

| 用户意图 | 主流程 | 详细参考 |
|---|---|---|
| 核对人员是否符合评分要求、测算证照得分 | 人员评分筛查 | 本文件“人员评分筛查” + `references/personnel-workflow.md` |
| 批量查询并截图协会人员信息 | 协会截图 | `references/association-screenshot-workflow.md` + `references/association-usage-guide.md` |
| 生成截图任务和完成状态清单 | 协会截图 | `references/association-screenshot-workflow.md` |
| 编制人员信息汇总（简历+证书+社保+截图） | 人员信息汇总 | `references/personnel-summary-workflow.md` + `references/personnel-workflow.md` |
| 把证书大图/身份证小图插入人员资质截图 Word | 资质 Word 组装 | `references/tender-qualification-workflow.md` + `references/tender-workflow.md` |
| 增删替换人员、调整标题分页与级别 | 人员信息汇总 / 资质 Word 组装 | 对应 workflow 参考 |
| **找不到某人毕业证/资格证/身份证扫描件** | 名册取证 | `scripts/scan_roster_certs.py` + `references/personnel-evidence-and-verification.md` 第二节 |
| **核实社保是否真的缴到目标月份** | 社保险真 | `scripts/verify_social_security.py` + 同上第三节 |
| **协会查询命中同名多人** | 协会截图 | `--member-no` 锁定会员编号 + 同上第四节 |
| **组队/复用往期团队/定人数档名单** | 人员评分筛查 | 同上第五节、第六节 |

旧文档中出现的 `cass-screenshot`、`personnel-summary`、`tender-personnel-qualification` 技能名，均指本技能内部对应模块。

## 硬性约束

- **Office 文档一律用 officecli**，禁止 python-docx/openpyxl/python-pptx 等库编辑文档；用 zipfile 只读提取图片/解析 XML 可以。
- **不要通过查看图片验收成果**，一律做结构/文本校验（officecli validate/issues/outline/annotated）。
- **改文档前先备份**，批处理失败从备份恢复后重跑。
- **人员必须核验机构**：截图/汇总前核对中国资产评估协会"所在机构"字段，已离司人员不可用，先问用户。
- **人员必须满足投标口径**：学历、从业年限、社保单位、证书年检、正式/见习会员类型按招标文件和评分表逐人核验。
- **不擅自去重**：登记卡中同一图片被引用两次（如身份证正反同图）按源文件原样保留。
- **候选人先确认再装配**：替换或增补人员前报告缺口和最坏扣分，得到用户确认后再操作主文档。

### 三条防错铁律（2026-11 沉淀，代价最贵的教训）

1. **社保不看文件名看法条**：目录叫"9月社保"不代表人人缴到 9 月。已实测 5 人空表/未缴混在齐全文件名里。**必须**跑 `scripts/verify_social_security.py` 逐张判定，空表(EMPTY)/缺月(MISSING)一律不得进名单。
2. **证书不按文件名 Glob，去名册 docx 里挖**：毕业证/学位证等图片常内嵌在《XX评估师一览表》《登记卡册》对应人名下方，图片名为 `imageNNN.png`，按文件名永久搜不到。用 `scripts/scan_roster_certs.py --scan`。
3. **协会查询锁定会员编号**：同名多人真实存在（"李四"命中 12190018 与 12000203 两人）。查单人时传 `--member-no`，否则可能截到别人。
4. **登记表复制后必须逐字段核人**：从现有人员登记表 deepcopy 出新表，只改姓名/年限，**身份证号、出生年月、证号、邮箱、手机、工作经历、擅长领域会全部沿用上一个人**——python-docx 不报错、Word 能正常打开、`validate_doc` 也扫不出，只有导 PDF 目检才看得见（2026-11-12 某国企单位：新加两人登记表里身份证/证号/邮箱全是项目负责人赵六的，投出去等同造假）。**核验**：跑 `bid-document/scripts/consistency_check.py` 的 H 项，会直接报"身份证号=xxx 被 A/B/C 共用"。13×6 登记表共 9 个必改字段（行0出生年月/行2身份证+学历/行5证号+年限/行6邮箱+手机/行7擅长领域/行8工作经历/行9个人经验/行10历史项目/行12签字图），合并单元格需**逐列写**。
5. **劳动合同有效期必查**：招标文件要求"本单位正式员工"时，认定证据=劳动合同+社保。老员工多为**无固定期限**（永久有效），新员工固定期限合同到期极易过期（实测 17 人 2 人已过期，一人过期 2 年多，因标书装订的是续签前旧版）。**核查姿势**：裁合同第 2 页下半部逐张目检，读"勾选第几种方式 + 固定期限横线是否真填 + 无固定期限起始日"；**不要用 OCR**（对下划线填空日期识别极不稳定）。过期后先向人事索取现行件——常态是公司早已续签、只是标书放了旧版，**不要自己造**。
6. **分公司人员不在总部名册里**：总部《资产评估师登记卡（N人）》、当月社保 PDF 普遍不含分公司人员（社保在分公司所在地缴纳）。给分公司人员备料直接跳过名册类 docx，走"向本人/人事索取 + 历史标书按证号搜"。

详细方法论见 `references/personnel-evidence-and-verification.md`（三个"不等于"、名册优先级、社保两种版式、负责人证据五级、两套名单口径）。

## 人员评分筛查

先拆解招标文件对人员的硬性条件和评分口径：

| 检查项 | 处理 |
|---|---|
| 数量 | 满足最低人数，并预留替补人员 |
| 学历 | 核验毕业证，通常要求本科及以上 |
| 从业年限 | 所有参评人员满足门槛，承诺书年限与配备表一致 |
| 证书类型 | 房地产估价师、资产评估师等按招标原词分类 |
| 一人多证 | 评分允许时分别计分，优先双证人员 |
| 会员类型 | 资产评估师登记卡标明正式或见习执业会员；从严评审时正式会员优先 |
| 社保 | 个人参保单位须为投标人或其分公司，并覆盖招标要求月份 |
| 证书状态 | 检查年检、有效期内和最新版本 |

每人标准材料五件套：

1. 身份证正反面。
2. 学历证书。
3. 招标期要求的社保证明。
4. 从业年限承诺书。
5. 对应执业资格证书/登记卡。

如果项目还要求协会查询截图，按模块一生成；人员材料汇总中再按评分表确定展示顺序。

## 模块一：协会人员截图

### 核心流程

1. 准备人员清单和目标机构全称。
2. 运行 `scripts/screenshot.py --names ... --org "机构全称" --output <目录>` 批量查询截图。
3. 自动处理智能翻页、机构验证、弹窗详情、部分姓名兜底搜索、失败重试。
4. 检查截图包含：姓名、所在机构（投标单位全称）、会员类别、执业年限。
5. 如还需详情页文本（学历/职称/执业年限/执业经历），运行 `scripts/extract_association.py --names ... --org ... --output <目录>`，输出截图 + `association_data.json`。

### 资源

- `scripts/screenshot.py` — 批量查询 + 截图（带重试与兜底搜索）
- `scripts/extract_association.py` — 详情页文本 + 截图（**查单人务必传 `--member-no` 防同名**）
- `templates/appraiser-list.py` — 人员清单模板
- `references/association-screenshot-workflow.md`、`references/association-usage-guide.md`

> 2026-11 更新：`extract_association.py` 新增 `--member-no`（按会员编号锁定行，命中同名会告警）、
> `--headless`；已移除"兜底取第一行"逻辑（旧行为会截错人）。

## 模块二：人员信息汇总 Word

### 核心流程

1. **定位**：目标"人员信息汇总"Word、证书源文件（登记卡/房估证书）、社保目录、待办人员名单。
2. **备份**：改动前另存一份备份。
3. **协会数据**：`scripts/extract_association.py --names ... --org "机构全称" --output <目录>`，得到截图 + 学历/职称/执业年限/执业经历，同时核验“所在机构”和会员类型。
4. **出生年月**：`scripts/ocr_idcard.py <身份证小图>`（协会不显示出生年月）。
5. **资格核验**：身份证、学历、社保单位、从业年限承诺书、执业证书和年检状态逐人核对；不满足的先报告用户。
6. **图片整理**：登记卡/房估大图从源文件提取并映射，社保按姓名匹配，协会截图来自步骤3。
7. **装配**：每人按"标题→简历表→登记卡→房估→协会截图→社保"顺序，用 officecli 表格克隆 + 单元格设值 + 图片插入。
8. **人员调整**：增删/替换/重编号、段前分页、标题级别调整。
9. **校验**：validate + issues + outline + 逐人核对。

### 数据口径

- 学历/专业/职称/执业年限：协会详情页
- 职业资格：以登记卡/房估证书文件实际出现为准
- 聘任时间：在目标机构的执业经历起始年
- 从事专业工作年限：协会"执业年限"取整；用户同意时可按年龄推算毕业时间
- 联系方式：使用当前投标机构确认的统一口径，不用历史项目中的旧电话
- 工作经历：协会执业经历（含前单位）；"从事的工作内容"按角色选用标准模板

人员材料的小节顺序必须统一。材料可能来自不同模板时，仍按五件套顺序重排，避免同一份汇总中不同人员结构不一致。

### 资源

- `references/personnel-summary-workflow.md` — 模块总流程
- `references/personnel-workflow.md` — 完整分步流程、officecli 命令、校验清单
- `scripts/extract_association.py`、`scripts/ocr_idcard.py`

## 模块三：人员资质截图 Word 组装

### 核心流程

1. **定位文件**：目标"人员资质截图"Word + 登记卡/证书源文件；若截图尚未获取，先执行模块一。
2. **备份**：改动前先另存备份。
3. **提取图片**：`scripts/extract_docx_media.py <源文件> <输出目录>` 提取 word/media 图片，按人归类。
4. **建立映射**：按名单把人名 → 图片文件名/尺寸对应起来，形成插入计划。
5. **插入图片**：用 officecli 在"N. 人名"段落后插入图片——先证书大图，再身份证小图；居中、尺寸按源文件原值。
6. **标题样式**（如用户要求）：只把人名段落样式设为 Heading2，不改变原文字格式，颜色显式锁黑。
7. **校验**：validate + 逐人核对图片数量/文件名/尺寸 + view issues + outline。

### 操作注意

- officecli 常驻进程跑长循环会管道 busy 卡死；分批执行，每次动态查询段落索引，用 `paraId` 或 `--after` 相对定位。
- 插入定位不要在一次操作里复用一个固定索引。
- 登记卡里偶有同一图片被引用两次，按源文件原样保留。

### 资源

- `references/tender-qualification-workflow.md` — 模块总流程
- `references/tender-workflow.md` — 完整分步流程、officecli 命令、校验清单
- `scripts/extract_docx_media.py` — 从 .docx 提取全部图片

## 流水线示例

> 补充（2026-10）：投标工具要求人员业绩附件（合同/发票/验票）分件上传时，PDF 拆分/清洗/合并走 `bid-document` 技能的 `scripts/pdf_attachments.py`（extract/clean/merge，clean 先 --audit-only 审计防误删合同日期），流程详见其 `../bid-document/references/pdf-attachment-pipeline.md`。
>
> 补充（2026-10-17）：投标工具的**项目团队情况导入模板**（Excel，一人一文件、3 工作表）填写，走 `bid-document` 技能的 `scripts/fill_import_excel.py`（MCP 入口 word-bid:fill_import_excel，先 --dry-run 预检；证号列自动文本格式防 18 位科学计数）；人员数据（职务/职称/年龄/学历/参加工作时间/履历/证号）的**供数口径**见其 `../bid-document/references/bid-tool-import-templates.md` 第三节——年龄=截至响应截止日周岁，工作年限与参加工作时间必须自洽，证号保留原始精度。

用户要求"给这批人做人员信息汇总"：

1. 按评分表筛人，先核查证书、学历、社保、年限和会员类型。
2. 用 `extract_association.py` 获取协会截图与详情页文本。
3. 用 `ocr_idcard.py` 识别出生年月。
4. 从登记卡/房估证书源文件提取大图，从社保目录匹配社保图。
5. 用 officecli 装配"人员信息汇总.docx"。
6. 逐人校验并报告候选人风险后交付。

用户要求"把证书和身份证图插到人员资质截图 Word"：

1. 若还没有截图，先跑 `screenshot.py` 获取人员截图。
2. 用 `extract_docx_media.py` 从证书源文件提取图片。
3. 用 officecli 按人插入证书大图和身份证小图。
4. 校验后交付。

## 资源目录

- `references/association-screenshot-workflow.md`
- `references/association-usage-guide.md`
- `references/personnel-summary-workflow.md`
- `references/personnel-workflow.md`
- `references/tender-qualification-workflow.md`
- `references/tender-workflow.md`
- **`references/personnel-evidence-and-verification.md`** ← 取证/验真/组队方法论（名册挖证、社保三态、同名防错、负责人证据五级、两套名单口径）
- `scripts/screenshot.py`
- `scripts/extract_association.py`（`--member-no` 防同名）
- `scripts/extract_docx_media.py`
- **`scripts/scan_roster_certs.py`** ← 按人提取名册类 docx 内嵌证件图（`--list` / `--doc` / `--scan`）
- **`scripts/verify_social_security.py`** ← 社保个人明细逐张验真（`--target YYYY-MM`，图片需 `--ocr`）
- `scripts/ocr_idcard.py`
- `templates/appraiser-list.py`
- `agents/openai.yaml`
