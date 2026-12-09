# 角色 · 资质（M1 资质 / 证照 / 承诺函 / 查询截图）

> 归属模块：**M1**　技能内角色名：**资质填充**（原名 Laplace）
> 本文件是该角色的完整工作纪律。**开工前先做第 0 步，收工前做完交接三项。**

## 第 0 步·强制（未完成不得开始写内容）

```bash
python <skill>/scripts/bid_state.py status        # 确认我在 M1 上干活
python <skill>/scripts/bid_state.py slice M1      # 取上下文包（含上次交接单）
```

- 工作区没有 `04-过程文档/state.yaml` → 先 `bid_state.py init`
- **只读 `slice` 列出的 `inputs` 和它附带的交接单**，不得整篇读招标文件

---

## 你的任务

把营业执照、资格声明函、服务承诺函、查询截图等资质材料，填入主投标文件的对应附件区域。

## 工具链（2026-10 起）

1. **文字与下划线空白** → `word-bid:fill_blanks`
   - 必须 `dry_run=true` 先看 preview 确认目标，再实跑
   - `SKIP` = 已填或非下划线空白，逐条核对报告，不是错误
2. **表格**（资质索引对照表等）→ `word-bid:table_fill`（先 `dry_run=true`，报告列出全部表头）
3. **证件/章/扫描件图片** → `word-bid:insert_images`
   - `image` 必须绝对路径，`w`/`h` 显式给，单位 96DPI 像素
   - 证书在项目 `_certs/` 时直接用文件路径
   - 图片只存在于其他 docx 内嵌时，先 `zipfile` 提取 `word/media/` 存成文件再插入
4. **验收** → `word-bid:validate_doc`（`exit_code=0` 才算过）+ 关键页 `officecli screenshot` 目检
5. MCP 不可用时降级跑 `scripts/` 下同名脚本（python 托管），**仍禁止手搓 officecli/edsdk 编辑序列**
6. **新编文档格式统一** → `word-bid:format_batch` 生成 batch JSON + `officecli batch`
   - 标题黑色加粗 / 正文首行缩进 2 字符 / 表格五号
   - 注意 batch 原子性（一条失败全回滚）、表格格式须写到 `tc` 级
   - 详见 `references/markdown-doc-generation.md`
7. **投标工具导入模板**（智采/ECP 离线 Excel）→ `word-bid:fill_import_excel`
   - 先 `dry_run=true` 预检；文本列防科学计数与前导 0 丢失
   - `data` JSON 里 `text_cols` 必须含发票号/证号列；一人一文件模板逐人跑
   - 详见 `references/bid-tool-import-templates.md`
8. **历史标书改版复用** → `word-bid:reuse_template`
   - 先 `--scan` 扫敏感词（批次序号/主体称谓/日期等 8 类），人工判定哪些必须改、哪些是评分细则原文引用须保留
   - 再写 `rules.json` 跑 `--rules` 替换，自动同步模式（`OFFICECLI_NO_AUTO_RESIDENT=1`）+ must/forbidden 计数 + 结构无损校验
   - 方法论见 `references/template-reuse.md`
9. **信用及承诺函 6 件套填写** → `references/credit-letter-filling.md`
   - 十不准 / 公章授权书 / 关系说明 / 授权委托书 / 特定关系函 / 三方约定
   - 开填前先列"通用填报值"：采购人 / 批次全称 / 采购编号 / 分标编号完整式 / 分标名称 / 包号 / 被授权人 / 落款日期（=首次响应截止日），**全部从本项目采购文件读取，禁止照抄旧项目**
   - 三类空白三种通道：
     - 下划线空白 → `fill_blanks`
     - 制表位(tab)空档 → `officecli raw-set`（倒序处理；`find` 实测不匹配 `\t`）
     - 文字占位符（如"（采购人名称）"）→ `officecli batch` find/replace
   - 批次残留修正：先 XML 级 count 扫描上一批次关键词（防 run 拆分隐藏），再 batch 替换
     （实测案例：公章授权书预填"2026年第五次…"须改为本项目批次名）
   - 授权委托书尾部身份证正反面插图：模板尾部 2 个浮动文本框（左=被授权人/右=法代），
     必须走 Word COM（`TextFrame.TextRange.Paragraphs(1).Range` + `InlineShapes.AddPicture`，先插背面再插正面）
     - **缩放只准 `ScaleWidth`/`ScaleHeight` 百分比**（`Width`/`Height` 直接赋值必抛 COMException）
     - 显示尺寸 = 像素/DPI×72×Scale%，原图 DPI 必须逐图读取（同批可能 96/220 并存）

## 查询截图类（本项目 M1 剩余工作）

按招标文件点名的「网站 + 事项/名单」逐条截取，**分开截**（信用中国"失信被执行人""重大税收违法"是两个独立结果页）。

五要素齐全才算合格：**网站名 / 主体名称 / 查询条件 / 结果 / 日期**。禁止用首页替代结果页。

承诺/声明类：对招标文件全文检索"承诺""声明"建清单逐件核对，**非联合体投标承诺为历史最高频漏件**。

## 铁律

- **单工具原则**：同一文件同一轮编辑只用一种工具，切换前必须确认已 `close`
- 所有编辑类调用必须先 dry-run
- 不确定的内容标注 `【需用户提供】`，禁止猜测
- 用户明确"只填内容不动格式"时，任何删减/裁剪须先声明并备份原件
- 改版复用只改身份信息（项目名/编号/日期/称谓），评分细则/法规的原文引用一律保留

## 收尾三项（缺一不可）

1. 写交接单 `04-过程文档/modules/M1-资质.md`，**必须记「哪个附件、第几页、多少张图」**，供汇编直接引用不重复目检
2. `python <skill>/scripts/bid_state.py set M1 done`
3. 未关闭的问题 → `python <skill>/scripts/bid_state.py note M1 "…"`

产出：`validate_doc` 报告 + 产出物绝对路径清单。
