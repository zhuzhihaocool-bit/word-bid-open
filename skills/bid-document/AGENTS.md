# bid-document 技能 AGENTS.md

## 信达竞聘书项目全程经验总结（2025-07-29）

### 项目完成度
- ✅ 竞聘书内容框架：五章正文 + 目录结构 → 完成
- ✅ 文档可正常用 Word 打开 → 已修复
- ✅ 封面：已修复（officecli batch 逆向插入）
- ⚠️ 资质图片：13张仅插入11张，显示依赖 XML 修复
- ⚠️ 部分格式：标题字体字号、段前段后仍需微调

### 核心教训
1. **图片插入用 Word COM，不用 Python 拼 XML** — 每张图片约40行 WPML drawing 代码，手工拼接极易出错
2. **封面独立文件，Word COM 合并** — 格式修复脚本容易误覆盖封面
3. **officecli 写文字，Python 修 ZIP，泾渭分明** — 混用导致反复修复
4. **子智能体输出必须是完整可交付物** — 半成品接力等于反复返工
5. **格式调整统一做一次，不要穿插在内容编写中**

### 文档致命错误的三大根因
1. `[Content_Types].xml` Default Extension 错误 → Word 完全不认识文档
2. ElementTree 改 namespace 前缀 → 图片不显示/功能异常
3. `_rels/.rels` 压缩方式 → ZIP_DEFLATED 导致无法打开

---

## 竞聘书项目内容模板（速查）

### 封面 batch JSON 模板
```json
// index 0 逆向添加：最后一条在最上面
[
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"竞聘书","bold":true,"size":"26pt","font.ea":"宋体"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"项目名称：...","bold":true,"size":"14pt","font.ea":"宋体"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"采购人：...","size":"14pt","font.ea":"宋体"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"供应商：...","size":"14pt","font.ea":"宋体"}},
  {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"align":"center","text":"","size":"12pt"}},
  {"command":"set","path":"/body/p[1]","props":{"align":"center","size":"14pt","font.ea":"宋体"}}
]
```

### 正文五章结构
一、资质证书复印件 → 二、工作方案 → 三、收费依据及报价 → 四、工作计划表 → 五、优惠条款及关联关系说明

### 关键数据
- 证书图片：13张（营业执照、资产评估、房地产估价、土地估价、证券期货、矿业权、ISO等）
- 收费：¥80,000（捌万元整），含6%增值税
- 落款：某某资产评估土地房地产估价有限公司 + 日期
- 页面设置：A4，页边距上下1440/左右1701，宋体正文11pt，1.5倍行距

### 参考文件路径
- 天津银行投标文件：`D:\工作\某某评估\投标\天津银行\不良资产批量转让\投标文件\`
- 长城资产投标文件：`D:\工作\某某评估\投标\长城资产管理天津分入库26\`
- 信达邀请函：`D:\工作\某某评估\投标\信达资产管理天津分\常用中介机构选聘邀请函（某某评估）(1).doc`

---

## 框架协议/入选库类项目经验（2026）

### 评分先算清

- 先提取资格性审查表、符合性审查表和评分因素表，再安排目录和篇幅。
- 分档规则要确认是否可叠加，不能把“分别封顶”误算成“二选一”。
- 评分索引页码使用 PAGEREF，总目录使用 TOC 域；保存后必须重新读取文档确认域已落盘。

### 业绩筛选

- 合同金额填委托合同服务收费，不填评估值。
- 起止时间必须同时有起点和终点。
- 合同日期缺失时不自行猜测；如用户授权推测，必须标注“拟，装订以实物为准”。
- 报告和合同同册优先；仅有委托函、框架协议的材料单独标风险。

### 人员与资质

- 人员评分可能按一人多证分别计分，优先选择双证人员并逐项测算。
- 每人材料按统一顺序组织：身份证、学历证、社保、从业年限承诺书、执业证书。
- 资产评估师登记卡要核验正式/见习会员类型；从严评标时见习会员存在扣分风险。
- 社保缴纳单位必须与投标人或其分公司一致。

### 合并与审查

- 跨文件合并继续使用 Word COM；`docxcompose`/`lxml` 只出现在历史试验记录中，不作为当前推荐路径。
- 方案、人员册、业绩表先独立成文，再逐附件合并。
- 交付前全文检索旧项目名、旧编号、其他城市名和模板占位符。
- 最终审查分为资格性、符合性和评分满分差距三层，高风险项先让用户决策。

---

## 往来函/外协文件经验（2026-11-11 某集团单位备选库调整）

### 先判函型，再动笔

- 客户文件只要求"邮件报送加盖公章的扫描件"→ 函内明确写 **"不接收纸质文件、无需邮寄"**，并删掉装订/密封/邮寄整块，只留 盖章→扫描→回传 三节。
- 客户要纸质件 → 才写装订、密封（封口骑缝章）、邮寄（收件信息按实际收件方）。
- **函里出现的每一个"密封/邮寄"，都必须能在客户文件里找到依据**；找不到就是上一版模板残留。

### 改函不手搓，跑生成器

- `scripts/make_letter.py`（MCP `make_letter`）：历史函作版式底版，只喂抬头/引言/章节/落款/日期，页眉 LOGO、页脚页码、红章浮动图原样继承。
- 顺序：`--dry-run` 看段落清单 → 实跑 `--out` → `--check` 验页数/红章越界/残留词。
- 只有底版版式特殊（定位不到落款或章锚点）才退回 editor_sdk 手工 recipe。

### 换凭证图与发回信，同样不手搓

- `scripts/swap_inline_image.py`（MCP `swap_inline_image`）：往来函/证明册里的凭证图（汇款回单、验票截图）换项目。只换 inline 图部件字节并按新图长宽比重算高度，落盘回读断言红章 `wp:extent/posV/posH` 一字节未变；定位优先 `--after-text "汇款凭证"`，新旧图格式不同会自动转成旧部件同格式（免 content-type 不匹配导致"图片无法显示"）。
- `scripts/outlook_mail.py`（MCP `outlook_mail`）：带扫描件/表格的回信走本机 Outlook，附件走本地路径。邮箱连接器（QQ 邮箱等）附件只能 base64 内联、无上传与草稿接口，几十 KB 的图实际发不出去。顺序 `--dry-run` → `--mode draft` 复核 → `--mode send`；**发件账号必须发送前显式指定**（`SendUsingAccount` 在草稿上不持久，默认账号常是另一个邮箱），`Send()` 返回≠已发出，最终以**服务器 sent 目录**为准。
- 代理机构入围/中标回执的三件套（登记表回传/代理费/通知书到付回寄）与专票六要素、回单取证要点见 `references/agency-mail-and-invoice.md`。

### 三条硬约束（都是踩过的）

1. **红章图片尺寸不得改**（`wp:extent` 一律不动）。章溢出页底 → 只调 `seal.v_offset`；横向不动。校验：`pymupdf get_image_info()` 读 bbox，必须落在 `page.rect` 内。
2. **删段落放到最后**：先改文字、后删段，否则 `doc.paragraphs` 索引漂移，改落款必报 IndexError。重建正文用 `anchor.addprevious()`，锚点段（含 `w:drawing`）永不留删。
3. **联系方式不能只放落款**：8cm 高的章会盖住联系人行，手机号须同时写进正文"回传要求"条。

### 一页控制

- 行距 1.15–1.2（实测 1.3 仍溢出到第 2 页）；章节之间不留空段，用段前 6pt 代替；落款前后空段自动收口。
- 每改一轮导 PDF 用 `ComputeStatistics(2)` 数页数，不靠肉眼。
