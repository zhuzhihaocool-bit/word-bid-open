# -*- coding: utf-8 -*-
"""
word_bid_mcp.py — word-bid MCP 服务器（方案三）：把 bid-document 的脚本封装为标准 MCP 工具

工具清单（均委托给同目录的已验证脚本，退出码语义与脚本一致）:
  - fill_blanks      下划线空白填充（必须先 dry_run=True）
  - validate_doc     zip 级只读校验
  - insert_images    锚点插图
  - table_fill       表格批量填数
  - structure_setup  标题级别/分节符/页码
  - generate_doc     manifest + docxtpl 声明式整册生成（方案四）
  - verify_performance  业绩三件套（合同+发票+验票）PDF 批量结构核查与证据图导出
  - extract_pdf_pages 按页范围从源 PDF 提取子文件（投标附件拆分）
  - clean_pdf_text    清洗 PDF 叠加文字层（日期白名单保留，先 dry_run=True 审计）
  - merge_pdf        多个 PDF 顺序合并（合同→发票→验票）
  - format_batch     生成 docx 整册格式刷 batch JSON（markdown 生成路线收官）
  - convert_pdf      批量 docx→PDF（win32com，稳定路线）
  - refresh_fields   刷目录/页码域 + 导PDF（抗COM崩溃，两轮刷域，专治大文档）
  - reuse_template   历史标书模板改版复用（敏感词扫描 / 规则化替换+结构无损校验）
  - fill_import_excel 投标工具导入模板通用填表（商务/技术 Excel，前导0保护+回读验证）
  - prepare_upload   递交上传包组装（价格PDF重命名"开标-…"+解压技术/商务zip → 上传云盘/包X）
  - paginate_docx    真实页码实测/目录定稿/{{章节号}}回填/导PDF（Word 优先、WPS 兜底）
  - build_envelope   密封封套/密封包封面生成（一页断言+残留扫描，参数化）
  - build_envelope_set 封套组生成（外包封+内包封正本/副本/开标一览表，分装项目用；页数==封套数断言）
  - perf_inventory   业绩素材库盘点与组合分析（扫描目录/读盖章台账/按评分要求组合测算/清单比对）
  - insert_perf_rows 业绩表行追加 + 证明材料页插入（按末行格式复刻，含 cantSplit/列宽/页码回填）
  - find_in_bids     跨历史投标文件全文检索定位合同页/业绩材料（返回文件+页码+业绩节结构）
  - build_shot_proof 截图组装证明册 PDF（A4横版，封面汇总表+一页一图，可裁浏览器侧栏）
  - scan_roster_certs 从名册类 docx 按人提取内嵌证件图（毕业证/资格证/身份证，文件名搜不到的金矿）
  - extract_docx_images 按「段落区间/关键词章节/姓名」提取内嵌原图（留 Word 原件、自动剔除身份证、裁切件告警、缩略图墙）
  - verify_social_security 社保个人明细逐张验真（判 OK/空表/缺月，防断缴人员混入团队）
  - make_letter      往来函/报送函改写生成（以历史函为底版，保留页眉与红章，内置页数/越界/残留校验）
  - swap_inline_image docx 内置凭证图换图（只换字节+重算高度，浮动红章几何断言未变）
  - outlook_mail     本机 Outlook 发信/存草稿（附件走本地路径，绕开 base64 内联限制）
  - letter_table_swap 表格式往来函换内容（退保证金/退款申请；固定表格布局治"改字后断行"，红章零改动）
  - fix_table_layout 表格版面病批量修复（列宽竖排/多组gridSpan拆表/整块跳页；先 report 再 widths|split|all）
  - pic_layout        图片段落排版治理（居中+首行缩进双归零）与就地转 A4 横向节（sectPr 归属/收尾段 pbb 冲突）
  - p2p_fill          商务/技术要求点对点应答表填充（分组行⊗应答行重建、自动补行、跨页表头）
  - verify_cert_name  证书串人核验（逐张 OCR 姓名 vs 人员小节标题，抓"张三位置放李四证书"）
  - ref_audit         交叉引用体检：查「页码全错」真因（书签打错位置/多项共用一书签/死数字冒充域）
  - build_envelope_set 封套组（外包封+正/副本/开标一览表三个内包封），按条款选 build_envelope 或本工具
  - cert_page_layout 人员资格证明材料排版（一份证明文件一页 / 两图一页切换，尺寸按原图比例算到版心）
  - export_pdf_range  只导目标页核验（按文本定位、可出 PNG，大文件自动降级切片）
  - personnel_pool    人员三证交叉池：证书名册×社保证件求交集，按门槛判够不够满档（含名册人数校验）
  - docx_integrity   "Word 能不能打开"结构体检（悬空 rId/孤儿页脚引用/书签失衡/docPr 重号），可一键修复

运行方式（注册在 ~/.workbuddy/mcp.json 的 mcpServers，stdio）:
  command: <你的用户名>/.workbuddy/binaries/python/envs/default/Scripts/python.exe
  args:    [<你的用户名>/.workbuddy/skills/bid-document/scripts/word_bid_mcp.py]
（venv python 必需：generate_doc 依赖 docxtpl；convert_pdf 依赖 win32com）

设计约定:
  - 每个 json 参数既接受 JSON 文件路径，也接受内联 JSON 字符串（内联自动落临时文件）
  - 全部工具透传脚本 stdout（含 REPORT_JSON 行），便于上层直接解析
  - 服务器本身不改文档，只调度脚本；编辑纪律（dry-run 先行/单工具/close）由脚本保证
"""
import os, sys, json, tempfile, subprocess

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

SCRIPTS = os.path.dirname(os.path.abspath(__file__))

from mcp.server.fastmcp import FastMCP

mcp = FastMCP(
    "word-bid",
    instructions=(
        "投标文件 Word 工具集。铁律：fill_blanks/table_fill/insert_images/structure_setup/"
        "clean_pdf_text 必须先以 dry_run=true 调用查看目标预览，确认无误后再实跑；"
        "交付前用 validate_doc 校验（exit_code=0 才算过）。"
        "PDF 附件三件套：extract_pdf_pages（拆分）/ clean_pdf_text（清洗，日期白名单保护）/ merge_pdf（合并）。"
        "业绩材料整理阶段用 verify_performance 先做三件套（合同+发票+验票）结构核查（先 dry_run=true）；"
        "发票开票日期/合同签订日期/红冲状态仍须人工目检（≥250dpi）。"
        "历史标书改版复用：reuse_template 先 scan 看敏感词归属，再按 rules 替换并做结构无损校验。"
        "投标工具导入模板（智采/ECP 离线 Excel）：fill_import_excel 先 --dry-run 看将写入的单元格，"
        "再实填（内置值类型保护/文本列防科学计数/回读比对/模板哈希校验）。"
        "云存储递交包：prepare_upload 组装上传文件（价格重命名为'开标-分标-包X-公司全称'，"
        "技术/商务文件名原样勿改；共7文件），先 dry_run=true 核对探测结果。"
        "页码：paginate_docx 走 COM 实测页面显示页码并回填 {{章节号}} 标记（toc=true 时"
        "先定稿目录再测页码，顺序不可反）；交付前先 check_markers=true 查残留占位符。"
        "开标日期变更：redate_docx 统一改全册落款日期（run 级替换，不破坏格式），"
        "先 dry_run=true 看命中处数与跨 run 失败项；加 pdf/list 参数可一次导出 PDF 并"
        "从 PDF 逐页实测生成「需重新盖章页清单」（含 PDF页+页脚页码两套口径）。"
        "已打印盖章的扫描件用 stamped 参数反查落款日期（无文本层自动 OCR，"
        "但被公章压住的页会漏识别，必须目视复核）。"
        "密封封套：build_envelope 参数化生成（先 dry_run=true 看排版档位）；"
        "**分装+外包封的项目（条款写『正本、所有副本、开标一览表分别装在三个内层信封中，"
        "所有投标文件再用一个外包封密封』）改用 build_envelope_set 一次出外包封+内包封多页**，"
        "页数==封套数断言，少一页即说明某封套被挤掉；判别见 references/sealed-envelope.md §一第四道闸门。"
        "版式一律照历史同型件（find 历史『密封封套』），禁止自创版式；"
        "公司名/地址/邮编一律读 assets/company.json，禁止各项目另抄一份。"
        "业绩整理：perf_inventory 先摸家底（scan 扫描目录 / from_ledger 读盖章台账），"
        "combine 按评分要求算组合与缺口；insert_perf_rows 往业绩表追加行并插证明材料页"
        "（自动处理 cantSplit / 列宽 fixed / 页码纯数字回填，先 dry_run=true）。"
        "业绩材料找不到时先跑 find_in_bids 跨历史投标文件全文检索（历史标书常整册装订"
        "「合同+报告+备案+专家意见+国企证明」），命中页码后用 extract_pdf_pages 抽出复用。"
        "甲方性质/注册资本证明册：build_shot_proof 把截图组装成 A4 横版证明册"
        "（先 dry_run=true 看页数预估；meta 里的性质标识必须照抄截图原文）。"
        "人员材料取证：**找不到某人毕业证/资格证时先跑 scan_roster_certs**——"
        "公司《XX评估师一览表》《登记卡册》每人都内嵌整套证件图，图片名为 imageNNN.png，"
        "按文件名 Glob 永远搜不到；用 scan 扫目录或 doc 指定册子，names 传姓名。"
        "**社保必须逐张验真**：目录名写'9月社保'不代表人人缴到9月（实测有空表/只缴到7月混在其中），"
        "用 verify_social_security 传 target=YYYY-MM 判定，图片需 ocr=true（约7s/份，只对关键人开）。"
        "往来函（给总公司研发中心的盖章/扫描/邮寄/费用类外协函）：**先分型再选工具**——"
        "叙述型（to/intro/sections 分段正文）用 make_letter；"
        "**表格式（正文只有一个六列表：项目/业务员/金额/时间/单位，如退保证金退款申请/费用请款）"
        "必须用 letter_table_swap**，因为改字会让自动布局表格重新分配列宽、日期与金额在连字符"
        "处断行（'2026-11-'/'23 17:04'、'5000.'/'.00'），手工改列宽极易白改（自动布局不看 gridCol）。"
        "两者都以历史同型函为底版参数化重出，**不要手工逐处改**——页眉 LOGO、页脚页码、红色印章浮动图必须原样继承。"
        "铁律：①红章图片尺寸(wp:extent)一律不得改动，溢出页底只靠 fit_seal 移位置；"
        "②先 dry_run=true 看段落清单/替换命中数；③实跑带 check=true 校验页数(>2页FAIL)/红章bbox越界/"
        "章压正文(gap<4pt FAIL)/must缺失/forbid残留/章尺寸真实比对；letter_table_swap 另会校验"
        "替换命中数是否等于 count 与 PDF 内日期金额有无被换行切断；④函型先判定报送形态"
        "（纸质→写装订密封邮寄；只收电子邮箱→写明'不接收纸质文件、无需邮寄'，删掉该整块），"
        "客户文件里找不到依据的'密封/邮寄'即是模板残留；⑤模板直接给原始函即可，脚本会自动"
        "清空红章锚点段的旧正文（clean.anchor）并删掉锚点后的'联系方式/邮箱'类残留段"
        "（clean.stray_drop），不需要再手工做'净化模板'；⑥章位默认 auto_fit 自动校准"
        "（章顶≈落款顶-seal_above），正文变长/变短都不用再手算 v_offset；⑦内容超过一页时"
        "用 sections[].page_break 把整节推到次页，避免'末页只剩落款'；⑧份数/收件人/回传渠道"
        "一律以本项目招标文件+用户当次指令为准（旧函的'一正二副''寄代理机构'是上一项目口径）。"
        "⑨**手持件/密封/份数每一节都要能落到条款号（原文举证）**——只写招标文件明示项并照抄其限定语"
        "（'签字或盖章''复印件加盖公章'一个都不能省）；惯例项（营业执照原件备查、授权代表授权书、"
        "逐页盖章、必须胶装）不得与明示项混写，要单列成'另建议……以备现场核对'。"
        "曾因此被用户质询'你是按照招标文件写的嘛'。详见 references/hq-letters.md §九之二。"
        "⑩节标题默认 keep_with_next（治页末孤标题）；PDF 被占用时脚本改走临时件+原子替换，"
        "不再 PermissionError。"
    ),
)


def _resolve_json_file(val: str, tag: str) -> str:
    """参数既可以是 JSON 文件路径，也可以是内联 JSON 字符串。返回文件路径。"""
    val = (val or "").strip()
    if val.startswith("{") or val.startswith("["):
        fd, path = tempfile.mkstemp(prefix="wordbid_%s_" % tag, suffix=".json")
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(val)
        return path
    if os.path.isfile(val):
        return val
    raise ValueError("%s 参数不是有效 JSON 文件路径，也不是内联 JSON" % tag)


def _run(script: str, args: list) -> dict:
    # 显式给子进程 PYTHONIOENCODING=utf-8：MCP 服务器由宿主拉起时环境里可能带着
    # GBK/936 代码页，子脚本按 GBK 写出、这里按 UTF-8 解码 → 中文全变乱码
    # （validate_doc 的 PASS 标签曾整片乱码）。强制两端都是 UTF-8。
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    # 超时可用 WORDBID_MCP_TIMEOUT 覆盖（秒）。默认 900s 对常规文档足够，
    # 但含大量扫描图的方案（4-5MB / 25 图级）跑 validate_doc 会稳定超时——
    # 那种场景优先改本地直调脚本，或把本变量调到 1800 再走 MCP。
    try:
        timeout = int(os.environ.get("WORDBID_MCP_TIMEOUT", "900"))
    except ValueError:
        timeout = 900
    try:
        p = subprocess.run(
            [sys.executable, os.path.join(SCRIPTS, script)] + args,
            capture_output=True, timeout=timeout, env=env)
    except subprocess.TimeoutExpired:
        return {
            "exit_code": -9,
            "stdout": "",
            "stderr": ("MCP 子进程超时（%ds）。大文档（4-5MB/多图）请改用本地直调："
                       "python %s --doc <docx> [其他参数]；"
                       "或设环境变量 WORDBID_MCP_TIMEOUT=1800 后重试。"
                       % (timeout, os.path.join(SCRIPTS, script))),
        }
    return {
        "exit_code": p.returncode,
        "stdout": p.stdout.decode("utf-8", "ignore"),
        "stderr": p.stderr.decode("utf-8", "ignore")[:800],
    }


@mcp.tool()
def fill_blanks(doc: str, fills: str, dry_run: bool = True) -> dict:
    """下划线空白填充（edsdk 上下文测量法）。

    fills 条目: {"tag","anchor","value"}（after 模式，可加 until/occurrence/allow_no_underline）
             或 {"tag","anchor","labels":[..],"values":[..]}（labels 模式，填 label 前空白）。
    必须先 dry_run=true 看 preview（前文□后文），确认不是已填值装饰段再实跑。
    返回 exit_code: 0 全 PASS / 1 有 SKIP / 2 有 FAIL。
    """
    fp = _resolve_json_file(fills, "fills")
    args = ["--doc", doc, "--fills", fp] + (["--dry-run"] if dry_run else [])
    return _run("fill_blanks.py", args)


@mcp.tool()
def validate_doc(doc: str, checks: str = "", max_blanks: int = 0) -> dict:
    """zip 级只读校验：must/forbidden/剩余下划线空白/占位符/图片表格统计。

    checks 可空；格式 {"must":[{"label","text"}],"forbidden":[...],"min_images":n,"min_tables":n}。
    交付前与 validate-bid.ps1（officecli 层）双跑。exit_code: 0 通过 / 2 有 FAIL。
    """
    args = ["--doc", doc, "--max-blanks", str(max_blanks)]
    if checks and checks.strip():
        args += ["--checks", _resolve_json_file(checks, "checks")]
    return _run("validate_doc.py", args)


@mcp.tool()
def insert_images(doc: str, images: str, dry_run: bool = True) -> dict:
    """在锚点处插入图片。images 条目: {"tag","anchor","position":"after|before|end","image":绝对路径,"w":px,"h":px}。
    图片路径必须绝对路径；w/h 建议显式给（96DPI 像素）。先 dry_run=true。"""
    fp = _resolve_json_file(images, "images")
    args = ["--doc", doc, "--images", fp] + (["--dry-run"] if dry_run else [])
    return _run("insert_images.py", args)


@mcp.tool()
def table_fill(doc: str, fills: str, dry_run: bool = True) -> dict:
    """表格批量填数（doc_set_table_cells）。fills 条目: {"tag","table":{"index":0}|{"header_match":"xx"},"cells":[{"row","col","text"}]}。
    row/col 1-based；先 dry_run=true（会列出全部表格的表头预览）。"""
    fp = _resolve_json_file(fills, "fills")
    args = ["--doc", doc, "--fills", fp] + (["--dry-run"] if dry_run else [])
    return _run("table_fill.py", args)


@mcp.tool()
def structure_setup(doc: str, config: str, dry_run: bool = True) -> dict:
    """标题级别/分节符/页码设置。config: {"headings":[{"match","level"}],
    "section_break_before":{"anchor","start_type"},"page_number":{...doc_set_page_number 参数}}。
    执行顺序 headings→分节符→页码（分节会使节索引后移）。先 dry_run=true。"""
    fp = _resolve_json_file(config, "config")
    args = ["--doc", doc, "--config", fp] + (["--dry-run"] if dry_run else [])
    return _run("structure_setup.py", args)


@mcp.tool()
def generate_doc(template: str, manifest: str, out: str, validate: bool = True) -> dict:
    """声明式整册生成（方案四）：jinja 模板 docx + manifest JSON → 新 docx。
    StrictUndefined：manifest 缺键直接失败，绝不静默留空。必须用 venv python 的服务端运行。"""
    fp = _resolve_json_file(manifest, "manifest")
    args = ["--template", template, "--manifest", fp, "--out", out] + (["--validate"] if validate else [])
    return _run("generate_doc.py", args)


@mcp.tool()
def verify_performance(perf_dir: str, out: str = "", dry_run: bool = True,
                       evidence_dpi: int = 400, only: str = "") -> dict:
    """业绩三件套（合同+发票+验票）PDF 批量结构核查与证据图导出。

    perf_dir 为业绩根目录（一级子文件夹=一项业绩）。
    dry_run=True 只盘点结构（缺件/页数/文本层/图片数），不渲染，先看有没有缺件。
    dry_run=False 额外渲染缩略图与证据图（发票/验票关键页 + 合同末2页签署页），
    并输出 report.json 到 out 目录。

    only 为逗号分隔的业绩名子串过滤（如 "业绩01,业绩04"），留空=全部。

    注意：本工具只做结构与数量核查（三件套齐全、发票张数≈验票页数）。
    发票开票日期/合同签订日期是否在业绩窗口、红冲状态、票号对应，
    必须按 references/performance-invoice-verification.md 人工目检（≥250dpi）。

    ★合同形态判读（2026-12-03 实测，只看首页标题会误判）：
    报"合同N页"后，必须**逐页渲染看第 2 页以后的正文**再定形态——
      · 首页是《XX委托书》+ 后附"框架合同"  → 合规（委托书=后期执行具体项目合同）
      · 首页标题含"子合同"+独立编号          → 合规（框架下的执行合同）
      · 只有框架合同、无任何执行层文件        → 真无效（招标文件明文）
    判据：搜正文 `本框架合同项下` / `附件明细表` / `子合同` / `按照…合同约定`。
    1 页的"合同"必然不完整（关键页缺失须补）。详见
    references/framework-contract-performance.md。
    exit_code: 0 结构齐全 / 1 有缺件或数量不符（需人工判断）/ 2 参数错误。
    """
    args = ["--dir", perf_dir, "--evidence-dpi", str(evidence_dpi)]
    if out and out.strip():
        args += ["--out", out]
    if only and only.strip():
        args += ["--only"] + [s.strip() for s in only.split(",") if s.strip()]
    if dry_run:
        args.append("--dry-run")
    return _run("verify_performance_pdfs.py", args)


@mcp.tool()
def extract_pdf_pages(src: str, config: str, out_dir: str = "", dry_run: bool = False) -> dict:
    """按页范围从源 PDF 提取子文件（投标附件拆分：业绩N/合同+发票+验票）。

    config JSON: [{"out": "业绩01_xx/1_合同.pdf", "pages": "13-20"}, ...]
    pages 支持 "13-20" / "13" / "13,15,17"。out 为相对路径时基于 out_dir（默认 config 同目录）。
    自动回读验证页数。exit_code: 0 全 PASS / 2 有 FAIL。"""
    fp = _resolve_json_file(config, "config")
    args = ["--src", src, "--config", fp]
    if out_dir:
        args += ["--out-dir", out_dir]
    if dry_run:
        args.append("--dry-run")
    return _run("pdf_attachments.py", ["extract"] + args)


@mcp.tool()
def clean_pdf_text(pdf: str, keep_pattern: str = "", dry_run: bool = True) -> dict:
    """清洗 PDF 叠加文字层（redaction）：删序号标题/分区标签/页脚页码，保护扫描图。

    日期类填空默认白名单保留（合同签署日期=关键信息，采购文件明文"无法辨认签订日期不认可"）。
    **必须先 dry_run=true** 审计将删除/保留的块清单，确认无关键信息误删后再实跑。
    keep_pattern: 追加保留正则（分号分隔多个，按行匹配）。实跑自动生成 .bak 备份。
    exit_code: 0 全 PASS / 2 有 FAIL。"""
    args = ["--pdf", pdf]
    if keep_pattern:
        for p in keep_pattern.split(";"):
            p = p.strip()
            if p:
                args += ["--keep-pattern", p]
    if dry_run:
        args.append("--dry-run")
    return _run("pdf_attachments.py", ["clean"] + args)


@mcp.tool()
def merge_pdf(parts: str, out: str, dry_run: bool = False) -> dict:
    """多个 PDF 顺序合并为一个（人员业绩附件三件套 → 单文件上传）。
    parts: 逗号分隔路径，按顺序合并（合同,发票,验票）。自动回读验证。
    exit_code: 0 全 PASS / 2 有 FAIL。"""
    args = ["--parts", parts, "--out", out] + (["--dry-run"] if dry_run else [])
    return _run("pdf_attachments.py", ["merge"] + args)


@mcp.tool()
def format_batch(doc: str, out: str = "", signs: str = "") -> dict:
    """生成 docx 整册格式刷 batch JSON（markdown 生成路线收官工序）。

    扫描 document.xml → 按标题/正文/表格三类生成 officecli batch JSON：
    标题宋体12pt加粗黑色无缩进、正文宋体12pt首行缩进2字符、表格10.5pt表头加粗。
    out 缺省时用 <doc>.batch.json。signs 为右对齐落款文本（| 分隔，如 "公司名|日期"）。
    本工具只生成 JSON，不修改文档；生成后由上层执行：
      OFFICECLI_NO_AUTO_RESIDENT=1 officecli batch <doc> --input <out>
    然后 officecli validate 验证。batch 是原子操作，失败全部回滚。"""
    out = out or (doc + ".batch.json")
    args = ["--doc", doc, "--out", out]
    if signs:
        args += ["--signs", signs]
    return _run("format_batch.py", args)


@mcp.tool()
def convert_pdf(files: str = "", dir: str = "", skip_existing: bool = False) -> dict:
    """批量 docx→PDF（win32com/Word COM）。files 逗号分隔或 dir 目录二选一。

    PowerShell 直调 COM 在批量循环中曾异常退出，本工具走 venv python 的
    win32com 稳定路线（服务器本身即 venv python 运行）。输出与源同目录同名 .pdf。
    exit_code: 0 全 PASS / 2 有 FAIL。"""
    args = []
    if dir:
        args += ["--dir", dir]
    elif files:
        args += ["--files"] + [f.strip() for f in files.split(",") if f.strip()]
    else:
        return {"exit_code": 2, "stdout": "", "stderr": "需要 files 或 dir 参数"}
    if skip_existing:
        args.append("--skip-existing")
    return _run("batch_convert_pdf.py", args)


@mcp.tool()
def export_pdf_range(doc: str, pfrom: int = 0, pto: int = 0,
                     find: str = "", out: str = "", out_dir: str = "",
                     render: bool = False, dpi: int = 150) -> dict:
    """只导出指定页码范围到 PDF（改完内容核验用，不要整本导）。

    为什么需要：投标文件常见 80–300MB / 200–400 页，整本导 PDF 一次 30–60 秒、
    40MB+；而改完一段内容只想目检那几页，整本导是纯浪费。本工具用 Word COM
    ExportAsFixedFormat(Range=3, From, To) 只导目标页，通常 0.3–1MB、几秒。

    **大文件自动降级**：>60MB 的 docx 走 COM `Documents.Open` 常报
    `-2147023170 远程过程调用失败`（小文件秒开，纯 COM 对大文档的弱点）。
    此时本工具自动切到「复用同目录同名 PDF + pymupdf 切片」路径，不硬碰 COM。

    doc      源 docx 路径
    pfrom    起始页（1-based）
    pto      结束页（含）
    find     按文本定位页码，空格分隔多个关键词（如 "业绩5 业绩6"）；
             自动取该文本所在页导出，可省 pfrom/pto
    out      --from/--to 模式的输出 PDF 路径
    out_dir  --find 模式的输出目录，默认源文件同目录 _parts
    render   导出后渲染 PNG（便于直接目检）
    dpi      渲染 DPI，默认 150

    exit_code: 0 成功 / 2 失败。
    """
    args = ["--doc", doc]
    if find:
        for kw in find.split():
            args += ["--find", kw]
    if pfrom:
        args += ["--from", str(pfrom)]
    if pto:
        args += ["--to", str(pto)]
    if out:
        args += ["--out", out]
    if out_dir:
        args += ["--out-dir", out_dir]
    if render:
        args.append("--render")
    if dpi != 150:
        args += ["--dpi", str(dpi)]
    return _run("export_pdf_range.py", args)


@mcp.tool()
def refresh_fields(doc: str, pdf: str = "", clean: bool = False, toc_size: int = 12) -> dict:
    """刷目录/页码域并可选导 PDF（抗 COM 崩溃，专治大文档）。

    大文档（30MB+/150页+）连续 COM 调用必崩：Save 报"命令失败"、
    ComputeStatistics 报 RPC_E_CALL_REJECTED。本工具内部按两轮刷域 +
    独立 DispatchEx 实例 + Quit 后 sleep 编排，并自动失败重试。

    必做原因：目录与 PAGEREF 是域缓存，不刷新就是旧页码；且刷域必须两轮
    （Repaginate → Fields.Update ×2），单轮拿到的仍是旧分页。
    clean=true 先清残留 WINWORD 进程与 ~$ 锁文件（保存失败的常见元凶）。
    目录字体自动统一为仿宋_GB2312（Word 刷域后恒回宋体）。

    exit_code: 0 成功 / 2 失败。"""
    args = ["--doc", doc]
    if pdf:
        args += ["--pdf", pdf]
    if clean:
        args.append("--clean")
    if toc_size != 12:
        args += ["--toc-size", str(toc_size)]
    return _run("refresh_fields_and_pdf.py", args)


@mcp.tool()
def reuse_template(doc: str, source: str = "", rules: str = "", scan: bool = False,
                   dry_run: bool = False) -> dict:
    """历史标书模板改版复用：把往期成品另存为本项目版本（clone-and-rename）。

    scan=true → 敏感词扫描（批次序号/采购方式/项目编号/主体称谓/活动用语/落款日期/盖章表述/地域单位），
    列出全部命中位置供人工判断哪些必须改、哪些是评分标准原文引用须保留。
    rules JSON → 按规则逐条 officecli 全局替换（自动 OFFICECLI_NO_AUTO_RESIDENT=1），
    并做三层验证：must_after/forbidden_after 文本计数 + media/blip/表格与 source 比对（结构无损）。

    rules 格式: {"replacements":[{"label","find","replace","expect"}],
                "must_after":[{"label","text"}],"forbidden_after":[{"label","text"}]}
    expect 为期望匹配处数（省略=-1 不校验）。

    **铁律**：先 scan 人工确认敏感词归属，再写 rules；模板原文引用（如评分细则里的
    "投标截止日""投标人"）不能盲改，只改落款/抬头/项目名/编号/日期。
    exit_code: 0 全 PASS / 1 有 SKIP（find 未命中，通常已改过）/ 2 有 FAIL。"""
    args = ["--doc", doc]
    if source:
        args += ["--source", source]
    if scan:
        args.append("--scan")
    if rules:
        args += ["--rules", _resolve_json_file(rules, "rules")]
    if dry_run:
        args.append("--dry-run")
    return _run("reuse_template.py", args)


@mcp.tool()
def fill_import_excel(template: str, out: str, data: str, dry_run: bool = False,
                      strict: bool = False) -> dict:
    """投标工具导入模板通用填表器（智采/ECP 离线 Excel：商务5件/技术2类）。

    data JSON: {"sheets":[{"match_name","start_row","rows":[[...]],
                            "text_cols":[...],"number_cols":[...],
                            "flag_cells":[[r,c]],"clear_flag_cells":[[r,c]]}],
                "checks":[["sheet","D3","期望值"]]}
    内置铁律：拒绝覆盖已存在输出；写前探边界并透明列出将被覆盖原值（strict=true 时拒绝）；
    文本列刷 @ 格式（票号/证号防科学计数与前导 0 丢失）；回读逐格比对；
    原始模板 SHA256 前后校验。先 dry_run=true 预检。
    人员模板必须一人一文件（工具手册明文）；细节见 references/bid-tool-import-templates.md。
    exit_code: 0 全 PASS / 1 有 SKIP / 2 有 FAIL。"""
    args = ["--template", template, "--out", out, "--data", _resolve_json_file(data, "importxlsx")]
    if dry_run:
        args.append("--dry-run")
    if strict:
        args.append("--strict")
    return _run("fill_import_excel.py", args)


@mcp.tool()
def prepare_upload(project: str, subbid: str, pkg: str,
                   company: str = "某某资产评估土地房地产估价有限公司",
                   price: str = "", tech_zip: str = "", biz_zip: str = "",
                   out: str = "", dry_run: bool = True, force: bool = False) -> dict:
    """递交上传包组装（国网双渠道·云存储侧）。

    把一个批次的递交文件组装为"上传云盘/包X"文件夹：价格 PDF 复制并重命名为
    开标-<分标名称>-<包X>-<公司全称>.pdf（公告规定命名）；技术/商务 zip（智采最终包）
    解压为 .gd/.json/.pdf（原名原样，一个字符都不要改）。共 7 个文件。
    自动探测：价格 *价格投标文件*.pdf、技术/商务 *+技术|商务文件+*.zip（排除"原始数据包"）。
    先 dry_run=true 核对探测与目标清单，再实跑。铁律：勿自行加密；技术/商务名勿改。
    细节见 references/bid-tool-submission-workflow.md。
    exit_code: 0 完成 / 1 有跳过警告 / 2 失败。"""
    args = ["--project", project, "--subbid", subbid, "--pkg", pkg, "--company", company]
    if price:
        args += ["--price", price]
    if tech_zip:
        args += ["--tech-zip", tech_zip]
    if biz_zip:
        args += ["--biz-zip", biz_zip]
    if out:
        args += ["--out", out]
    if dry_run:
        args.append("--dry-run")
    if force:
        args.append("--force")
    return _run("prepare_submission_upload.py", args)


@mcp.tool()
def paginate_docx(docx: str, toc: bool = False, toc_anchor: str = "",
                  pdf: bool = False, pdf_path: str = "", exclude_before: int = 0,
                  check_markers: bool = False, report: str = "",
                  engine: str = "Word.Application|Kwps.Application") -> dict:
    """真实页码实测 + 目录定稿 + {{章节号}} 标记回填 + 导 PDF（Word/WPS 双引擎）。

    解决「评分索引表页码靠手填」这个高频废标点：python-docx 算不出页码，本工具走
    COM 拿**页面显示页码**（Information(1)，不是绝对页序），把正文里预埋的
    `{{11.1}}` 替换成 `P19`。

    用法要点：
    - 先 check_markers=true 只读扫一遍残留标记（不开 COM、不改文件），确认预埋情况；
    - 正式回填时 toc=true 会在**同一次会话**内先定稿目录再测页码（顺序反了页码就作废）；
    - 最终递交格式是 PDF 时，以 PDF 实测页码为唯一标准，docx 页码只作定位。
    引擎：Word.Application 优先、Kwps.Application 兜底（只装 WPS 的机器自动回落）。
    内置自测：传 docx="--selftest"。
    细节见 references/audit-methodology.md「页码与索引一致性」。
    exit_code: 0 成功 / 1 有未解析标记需人工处理 / 2 失败（含两个引擎都不可用）。"""
    if docx == "--selftest":
        return _run("paginate_docx.py", ["--selftest"])
    args = [docx]
    if check_markers:
        args.append("--check-markers")
    if toc:
        args.append("--toc")
        if toc_anchor:
            args += ["--toc-anchor", toc_anchor]
    if pdf:
        args.append("--pdf")
    if pdf_path:
        args += ["--pdf-path", pdf_path]
    if exclude_before:
        args += ["--exclude-before", str(exclude_before)]
    if report:
        args += ["--report", report]
    if engine:
        args += ["--engine", engine]
    return _run("paginate_docx.py", args)


@mcp.tool()
def perf_inventory(mode: str, roots: list[str] | None = None, xlsx: str = "",
                   sheet: str = "", inventory: str = "", out: str = "",
                   need_type: int = 3, require_evidence: str = "contract",
                   prefer_owner: str = "", exclude: str = "",
                   a: str = "", b: str = "", limit: int = 30,
                   probe_pages: int = 3) -> dict:
    """业绩素材库盘点与组合分析。业绩整理的第一步：先摸清家底，再决定选哪几项。

    mode 四种：
      scan        扫描目录产出结构化清单（roots 必填）——按用地类型/业务类型/证据形态
                  自动判型，从备案页正文抽取备案号/查询码/委托方/报告编号/日期
      from_ledger 从报告盖章台账 Excel 提取全量清单（xlsx 必填）——台账是最权威的报告清单
      combine     按评分要求做组合测算（inventory 必填）——输出推荐项目、类型覆盖情况、缺口
      diff        比对两个清单，找出只在一边出现的（a/b 必填）

    **用地类型判型闸门（重要）**：脚本先判断是否为土地估价报告（命中"土地使用权/宗地/
    地价评估"等），并排除干扰项（土地增值税/房地产市场租金/房屋建筑物），再判用地类型。
    否则"职业技术学院资产处置"会被误判成教育科研用地、"土地增值税"报告会被误当土地业绩。

    **证据形态五级**：qr_code（备案二维码页，可在线核验，最优）> contract（委托合同，
    含双方盖章/金额/服务内容）> report_cover（仅封面正文）> ledger_only（仅台账记载，
    不可用）> unknown（待核）。require_evidence 控制组合测算的最低门槛。

    **组合决策两个维度**（不能只看一个）：
      - 类型覆盖（need_type）：评分常见"类似项目每项X分"，用地类型分散能体现专业面；
        但本项目若为收储+出让两类业务，业务类型覆盖同样重要。
      - 同业主纯度（prefer_owner）：委托方相同的业绩说服力最强，优先选入。

    exit_code: 0 正常 / 2 参数错误或缺依赖。
    """
    args = [mode]
    if mode == "scan":
        if not roots:
            return {"exit_code": 2, "stdout": "", "stderr": "scan 需要 roots"}
        args += ["--roots"] + list(roots)
    elif mode == "from-ledger":
        if not xlsx:
            return {"exit_code": 2, "stdout": "", "stderr": "from_ledger 需要 xlsx"}
        args += ["--xlsx", xlsx]
        if sheet:
            args += ["--sheet", sheet]
    elif mode == "combine":
        if not inventory:
            return {"exit_code": 2, "stdout": "", "stderr": "combine 需要 inventory"}
        args += ["--inventory", inventory,
                 "--need-type", str(need_type),
                 "--require-evidence", require_evidence]
        if prefer_owner:
            args += ["--prefer-owner", prefer_owner]
        if exclude:
            args += ["--exclude", exclude]
    elif mode == "diff":
        if not (a and b):
            return {"exit_code": 2, "stdout": "", "stderr": "diff 需要 a 和 b"}
        args += ["--a", a, "--b", b, "--limit", str(limit)]
    else:
        return {"exit_code": 2, "stdout": "", "stderr": "未知 mode：%s" % mode}

    if out:
        args += ["--out", out]
    if mode == "scan":
        args += ["--probe-pages", str(probe_pages)]
    return _run("perf_inventory.py", args)


@mcp.tool()
def insert_perf_rows(docx: str, config: str = "", dry_run: bool = True,
                     fill_pages: str = "") -> dict:
    """向已存在的业绩表按末行格式追加行，并在对应标题后插入证明材料页。

    解决"业绩表加行后格式跑掉"的反复问题：新增行必须复刻末行的单元格格式，
    且要同步处理三件事，否则版面会崩：
      1. **cantSplit**：多行业绩表易跨页断裂，整行被拆到两页很难看；逐行设行不跨页
      2. **列宽 fixed**：加了行后 Word 会重排列宽把某列压窄（曾把"证明材料页码"列
         从 1060twips 压到显示异常）；须显式设 tblLayout=fixed 并统一 gridCol/tcW
      3. **页码列纯数字**：PAGEREF 域在插行后会漂移（曾把业绩6的页码显示成81），
         必须按 PDF 实测页码回填纯数字，不能用域

    config JSON（相对路径基于 docx 同目录）：
      {
        "table_hint": "用户单位名称",          // 表头含此文字的表即为业绩表
        "rows": [
          {"seq": "7", "client": "…", "content": "…", "contact": "…", "amount": "7,100.00"}
        ],
        "evidence": [
          {"heading": "业绩7　…", "images": ["a.png", "b.png"]}
        ]
      }
    evidence 的图片按现有 VML 格式插入（421.55pt×595.75pt，A4 比例，居中 keepNext），
    与既有业绩证明材料页完全一致；一张图=一页。

    fill_pages: 逗号分隔的页码（如 "79,80,81"），按 rows 顺序回填页码列。

    先 dry_run=True 看将追加几行、定位到哪张表，确认后实跑。
    exit_code: 0 全 PASS / 2 有 FAIL。
    """
    fp = _resolve_json_file(config, "config")
    args = ["--docx", docx, "--config", fp]
    if fill_pages:
        args += ["--pages", fill_pages]
    if dry_run:
        args.append("--dry-run")
    return _run("insert_perf_rows.py", args)


@mcp.tool()
def check_consistency(doc: str, pdf: str = "", expect: str = "",
                      report: str = "", skip_images: bool = False,
                      skip_splice: bool = False, extra_pattern: str = "",
                      skip_fields: bool = False,
                      skip_controlled: bool = False) -> dict:
    """改版后一致性核查（只读）：查"前后对不对得上"，补 validate_doc 的盲区。

     validate_doc 管"该有的有没有"（must/forbidden/空白/占位符）；
    本工具管"前后矛盾"，专治加人/加节/删段/换图/改字之后顾此失彼。八项检查：

      A. **总人数口径冲突** —— 全册扫"共 N 人/配备人员 N 名/全体 N 人"等总人数表述，
         数值不一即报严重。已内置排除规则：分组人数（"4个组共8人"）、
         "负责人1名+服务人员8名=合计9人"这类子口径，不会被误判。
      B. **序号重复/跳号** —— 只在同一连续区块内比"1. 2. 3."加粗小标题；
         遇 Heading 或编号回退即断块。加节后忘改后续序号（出现两个"4."）能被抓到。
      C. **绝对化承诺** —— 搜"一人不加/不增不减/不减少不增加/N人名单不变"，
         人员刚变动过时这些表述极易自相矛盾，提示人工确认。
      D. **图片变形** —— 比对正文图片的显示宽高比 vs 源图真实比例，偏差 >10% 报严重
         （典型场景：竖版证书硬套横版框被压扁）。
      E. **PDF 页码连续性** —— 给了 pdf 时校验页脚页码与页序是否一致。
      F. **人员表格行数对照** —— 多张人员表（拟投入人员表/岗位表/AB角表）人数应一致，
         加了人但漏改某张表能被抓到。
      G. **文本替换拼接残留** —— 抓 run 级替换的典型事故：日期尾部残留
         （"2026-11-091"）、中文日期月份重复（"2023年3月11月"）、金额小数位异常
         （"12.5050"）、书名号/括号重复、空方括号占位、全角下划线残留。
         **这类错误不报错、肉眼难发现，validate_doc 的关键词匹配也抓不到**，
         只能靠模式扫描。已内置排除：日后面跟时刻（"2026年11月12日18:00"）不算残留。
      H. **登记表字段串人** —— 同一批登记表（首行首列="姓名"、行数>=8）里，若两个
         不同姓名共用同一身份证号/证书号/邮箱/手机/出生年月，即判定为"复制模板后
         没逐字段改写"。**这是最隐蔽也最丢人的错误**：python-docx 不报错、zip 校验
         通过、Word 能正常打开，只有导 PDF 目检才看得见（2026-11-12 实测：新加的
         两人登记表里身份证、证号、邮箱、工作经历全是上一个人的）。
      I. **受控字段擅自改写** —— 招标文件给出的"标的名称"只能原样照抄。本项专抓三类
         事故（2026-10 某土地项目实测，人工连错两次）：①标的名称加"（第N包）"后缀；
         ②把项目名称填进标的名称栏（"标的名称"与"项目名称"是两个字段、出处不同）；
         ③名称重复词（"2026年度土地评估服务项目项目"——跨 run 拆分会把"项目"分到两个
         run 里，肉眼扫一遍看不出）。详见 references/bid-field-disambiguation.md。

    参数：
      doc            被查 docx（必填）
      pdf            同版 PDF（可选，用于 E 项页码核查）
      expect         预期值，如 "人数=11,服务人员=8"（可选；给了就额外比对）
      report         输出 JSON 报告路径（可选）
      skip_images    跳过 D 项（图片多时较快，默认 False）
      skip_splice    跳过 G 项（拼接残留扫描）
      skip_fields    跳过 H 项（登记表字段串人检查）
      skip_controlled 跳过 I 项（受控字段擅自改写检查）
      extra_pattern  补充 G 项模式，格式 "正则=说明"，多项用英文逗号分隔。
                     **旧项目名残留扫描就靠它**，如 "经开区=旧项目名残留,某化工集团=旧项目名残留"

    典型用法：
      # 人员变动后
      check_consistency(doc="…v1.71.docx", pdf="…v1.71.pdf", expect="人数=11")
      # 改版复用后（同时扫旧项目名残留）
      check_consistency(doc="…新项目.docx", extra_pattern="经开区=旧项目名残留")
      # 改日期/改金额/取代换后
      check_consistency(doc="…改期后.docx", pdf="…改期后.pdf")

    退出码：0 无问题 / 1 有警告 / 2 有严重问题（严重项必须逐条处置）。
    方法论见 references/insert-delete-cascade.md、references/personnel.md
    与 references/audit-vs-user-verdict.md（改后复核 6 项）。
    """
    args = ["--doc", doc]
    if pdf:
        args += ["--pdf", pdf]
    for kv in [x.strip() for x in expect.split(",") if x.strip()]:
        args += ["--expect", kv]
    if report:
        args += ["--report", report]
    if skip_images:
        args.append("--skip-images")
    if skip_splice:
        args.append("--skip-splice")
    if skip_fields:
        args.append("--skip-fields")
    if skip_controlled:
        args.append("--skip-controlled")
    for kv in [x.strip() for x in extra_pattern.split(",") if x.strip()]:
        args += ["--extra-pattern", kv]
    return _run("consistency_check.py", args)


@mcp.tool()
def redate_docx(doc: str = "", new_date: str = "", old_date: str = "",
                pdf: str = "", list_out: str = "", dry_run: bool = True,
                scan_only: bool = False, stamped: str = "", engine: str = "auto") -> dict:
    """开标日期变更：统一改全册落款日期 + 生成「需重新盖章页清单」+ 盖章件反查。

    为什么不能用普通文本替换：落款日期在 OOXML 里被拆成 6 个 run
    （['2026 ', '年', ' 10 ', '月', ' 20 ', '日']），按段落文本 replace 会把整段
    合并成一个 run——字号、字体、间距、右对齐全丢，影印件上一眼能看出是"贴上去的"。
    本工具用字符偏移定位到「月」后那个 run，只改日号两位数字，其余零改动
    （实测 684 个包部件只有 document.xml 变化，图片/样式/分节一律不动）。

    四种用法：
      1. 预检（默认 dry_run=true）：看会命中多少处、有无跨 run 失败、同时列出
         "其它候选日期"防止误伤（如公司成立日期 2008-05-26 不会被顺手改掉）
      2. 实改 + 出清单：dry_run=false + pdf=… + list_out=… 一次完成
         「改期 → 回读校验 → 刷新域导 PDF → 逐页实测落款页 → 出 xlsx 清单」
      3. 只统计：scan_only=true
      4. 盖章件反查：stamped=盖章扫描件.pdf（无文本层自动 OCR 落款区 35%~98%）
         注意：公章压住日期时 OCR 会整段漏识别，不确定的页必须目视复核

    页码口径（最容易错的地方）：清单同时给「PDF页」和「页脚页码」两列。
    两者偏移由封面/目录页数决定、逐项目不同（本项目为 页脚 = PDF 页 − 2），
    一律实测，禁止按固定差值换算。清单必须基于最终 PDF 生成，换版重导要重跑。

    参数：
      doc       源 docx（改期模式必填）
      new_date  目标日期 2026-10-23（也接受 2026年10月23日）
      old_date  旧日期；留空则自动探测"除新日期外最常见的日期"
      pdf       导出的 PDF 路径（给了才出页码清单；次次重导，域缓存不可信）
      list_out  盖章清单 xlsx 输出路径
      dry_run   默认 True（只预览不写文件）；实改必须显式 False
      scan_only 只统计旧/新日期各多少处
      stamped   改为核对盖章扫描件（此时 doc 可留空）
      engine    auto|word|wps（默认 auto：Word 优先、WPS 兜底）

    退出码：0 成功；1 有需人工处置项（跨 run 失败/旧日期残留/盖章件日期不符）；2 失败。
    方法论见 references/redate-and-seal-list.md。
    """
    args = ["--new-date", new_date]
    if doc:
        args += ["--doc", doc]
    if old_date:
        args += ["--old-date", old_date]
    if stamped:
        args += ["--stamped", stamped]
    if pdf:
        args += ["--pdf", pdf]
    if list_out:
        args += ["--list", list_out]
    if scan_only:
        args.append("--scan-only")
    if not dry_run and doc:
        args.append("--apply")
    if engine and engine != "auto":
        args += ["--engine", engine]
    return _run("redate_docx.py", args)


@mcp.tool()
def build_envelope(info: str = "", out: str = "", name: str = "", no: str = "",
                   packages: str = "", open_time: str = "", seal_text: str = "",
                   content: str = "", company: str = "", dry_run: bool = True,
                   check: bool = True, forbid: str = "", copy_mark: str = "") -> dict:
    """生成投标「密封封套 / 密封包封面」（一页 A4，自动排版 + 一页断言 + 残留扫描）。

    为什么必须有这个工具：封套每个项目都要做，字段极少但极易漏改——忘改旧项目名、
    单行折行、溢出第二页、把旧项目邮编地址抄过来，任一项都可能是废标风险。
    本工具把四类事故固化为机器检查。

    info    info.json 路径（含 project/content/company 三段，也接受内联 JSON）。
            推荐每项目存一份，改开标时间只改 open_time 后重跑。
    out     输出 docx 路径。
    name/no/packages/open_time/seal_text/content
            逐字段覆盖 info；content 为 "正本,副本,电子版" 份数，如 "1,4,2"。
    company 公司信息 json，缺省读技能目录 assets/company.json（公司名/地址/邮编/
            电话/法定代表人/默认授权代表）。禁止在各项目里另抄一份公司信息。
    dry_run 默认 true：只演算排版档位（行距/字号/估算高度/告警）不落盘，先看一眼。
    check   默认 true：落盘后转 PDF 实测页数（≠1 页即 FAIL）+ 扫页眉页脚残留。
    forbid  逗号分隔的残留词，如 "南开,2026JYZX-GK-021"，命中即 FAIL。
    copy_mark  正副本标识（分装项目必填）：
            "checkbox" = 印「□ 正本　□ 副本」勾选框（**推荐**，一版文件打两份，
                          一份勾正本一份勾副本，物理上不会打错）；
            "正本" / "副本" = 印「（正本）」「（副本）」固定字样（仅当两册分别
                          用不同文件打印时使用）；
            留空 = 不印（合装项目）。
            带标识会自动多试行距档（3→6 档），因标识占约 34pt 高。

    必填校验：项目名称/项目编号/开标时间缺一即 FAIL（这三种缺失属废标风险）。
    退出码：0 成功（含 check 全过）/ 2 失败。

    版面依据（复刻实绩版）：A4 竖版、四边距 1.27cm、标题黑体 36pt、
    信息栏宋体 15pt 加粗左缩进 2.1cm、顶底横线用段落下边框（**不要**用下划线空格，
    Word 会裁掉行尾空格导致横线整条消失）、中缝密封条用 • 点线供打印裁切。
    编排顺序对齐招标文件「密封和标记」条款：项目名称→编号→所投包号→
    投标人名称（盖章）→地址→邮编→电话→授权代表→法定代表人→内含明细→启封说明。
    """
    out_dir = os.path.dirname(os.path.abspath(out)) if out else ""
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    return _run("build_envelope.py", _envelope_args(
        info, out, name, no, packages, open_time, seal_text, content,
        company, dry_run, check, forbid, copy_mark))


@mcp.tool()
def build_envelope_set(info: str = "", out: str = "", company: str = "",
                       dry_run: bool = False, check: bool = True,
                       forbid: str = "") -> dict:
    """生成投标「封套组」：外包封 + 内包封（正本/副本/开标一览表），一次出多页。

    与 build_envelope 的分工（选错会白做一遍）：
      - 条款写「正本、副本分别用信封密封」或「全部封入 1 个密封包」
        → 用 build_envelope（单页封套）
      - 条款写「正本、所有副本、开标一览表分别装在**三个内层信封**中，
        所有投标文件**再用一个外包封**密封」
        → 用本工具（N 个内包封 + 1 个外包封）

    判据见 references/sealed-envelope.md §一「第四道闸门」，核心是数条款里
    列了几类内层信封、有没有"外包封"三个字。

    info    info.json 路径（或内联 JSON）。结构：
            {"project": {"name","no","open_time","bid_date","seal_text"},
             "company": {"authorized_rep","rep_title"},        // 覆盖项，其余读 company.json
             "envelopes": [{"title","subtitle","note":[...],"rows"/"skip",
                            "seal_text","seal_tail"}]}
            envelopes 不填 = 只出 1 页外包封。四个封套的写法见脚本头注释。
    out     输出 docx（PDF 同名同目录）。建议命名「密封封套（项目简称 投标文件）.docx」。
    company 公司信息源，缺省 assets/company.json；公司名/地址/电话一律读该源，禁止硬编码。
    dry_run 只看每页会印哪些行、几条说明，不落盘。
    check   默认 true：转 PDF 断言页数 == envelopes 数（少一页说明某封套被挤掉），
            并扫 forbid 残留词。
    forbid  逗号分隔残留词，把上一项目的简称/编号/日期都塞进去，如
            "某项目,某项目编号,2026年11月17日"。

    版式照历史件（无外框、宋体大字、顶底"•••••• 密 •••••• 封 •••••• 条 ••••••"、
    项目信息逐行左对齐、末行"密封处加盖公章及法人章"），**不要自创版式**——
    用户对此有过明确否决（"样式不对"）。

    退出码：0 成功 / 2 页数不符或有残留词。
    """
    args = []
    if info:
        args += ["--info", _resolve_json_file(info, "envelope_set_info")]
    if out:
        args += ["--out", out]
        d = os.path.dirname(os.path.abspath(out))
        if d:
            os.makedirs(d, exist_ok=True)
    if company:
        args += ["--company", company]
    if dry_run:
        args.append("--dry-run")
    if check:
        args.append("--check")
    if forbid:
        args += ["--forbid", forbid]
    return _run("build_envelope_set.py", args)


def _envelope_args(info, out, name, no, packages, open_time, seal_text, content,
                   company, dry_run, check, forbid, copy_mark=""):
    args = []
    if info:
        args += ["--info", _resolve_json_file(info, "envelope_info")]
    if out:
        args += ["--out", out]
    for flag, val in (("--name", name), ("--no", no), ("--packages", packages),
                      ("--open-time", open_time), ("--seal-text", seal_text),
                      ("--content", content), ("--company", company)):
        if val:
            args += [flag, val]
    if dry_run:
        args.append("--dry-run")
    if check:
        args.append("--check")
    if forbid:
        args += ["--forbid", forbid]
    if copy_mark:
        args += ["--copy-mark", copy_mark]
    return args


@mcp.tool()
def find_in_bids(roots: list[str], keywords: list[str], exts: str = ".pdf,.docx",
                 min_size_kb: int = 200, max_hits: int = 60,
                 structure: bool = False, out: str = "") -> dict:
    """跨历史投标文件全文检索，定位合同页/业绩材料所在文件与页码。

    **业绩材料找不到时的第一条路**：历史投标文件往往整册装订了「合同 + 报告 +
    备案表 + 专家审核意见 + 国企证明」，比翻底稿/档案室快得多。定位后用
    extract_pdf_pages 按页范围抽出独立 PDF 即可直接复用。

    roots     搜索根目录（可多个，也接受单个文件路径）
    keywords  关键词列表（任一命中即记录）；建议取项目名主干（如"尚品商务楼"），
              长串项目全名命中率反而低
    exts      扩展名，默认 .pdf,.docx
    structure 额外输出业绩节结构节点（"业绩七 …"/"（1）合同"/"一、合同复印件"），
              便于判断该业绩材料是否成套
    out       JSON 输出路径（可选）

    返回的 hits[].pages 是命中页码（1-based，PDF 物理页），直接喂给
    extract_pdf_pages 的 pages 参数即可导出。
    0 命中常见原因：纯扫描件无文本层（需 OCR 兜底）、min_size_kb 过高、关键词过长。

    exit_code: 0 正常 / 2 参数错误。
    """
    args = ["--roots"] + list(roots) + ["--keywords"] + list(keywords)
    args += ["--exts", exts, "--min-size-kb", str(min_size_kb), "--max-hits", str(max_hits)]
    if structure:
        args.append("--structure")
    if out:
        args += ["--out", out]
    return _run("find_in_bids.py", args)


@mcp.tool()
def build_shot_proof(dir: str, out: str, title: str = "", subtitle: str = "",
                     meta: str = "", trim_right: int = 0, portrait: bool = False,
                     footer: str = "", dry_run: bool = True) -> dict:
    """把企业信息截图组装成「证明册」PDF（A4 横版，封面汇总表 + 一页一图）。

    典型场景：招标要求"大型国企业绩"须提供甲方注册资本≥5000万 + 国有企业性质证明，
    逐家截图后需要装订成册。手工排版费时且容易被压缩糊掉，本工具一键出册。

    dir          截图目录（jpg/png；文件名以 _ 开头的自动跳过）
    out          输出 PDF 路径
    title/subtitle  封面标题（如"大型国企业绩"/"甲方国有企业性质及注册资本证明"）
    meta         JSON：文件名/主体名/注册资本/性质标识/补充页，形如
                 [{"file":"01_某某.jpg","name":"某某公司","cap":"1,186,371.91",
                   "tag":"国有企业","extra":"01b_某某_股东信息.jpg"}, ...]
                 参数传 JSON 文件路径或内联 JSON 字符串。tag 必须照抄截图原文
                 （国有企业/省管国企/央企子公司/县（区）管国企），不得拔高。
                 被 extra 引用的图片不会重复独立成页。
    trim_right   裁掉右侧像素（浏览器扩展侧栏约 60；宽度≤1550 的图视为已裁，自动跳过）
    dry_run      只打印排版预估不落盘（建议先看）

    exit_code: 0 正常 / 2 参数错误 / 3 目录内无可用图片。
    """
    args = ["--dir", dir, "--out", out]
    if title:
        args += ["--title", title]
    if subtitle:
        args += ["--subtitle", subtitle]
    if meta:
        args += ["--meta", _resolve_json_file(meta, "shot_proof_meta")]
    if trim_right:
        args += ["--trim-right", str(trim_right)]
    if portrait:
        args.append("--portrait")
    if footer:
        args += ["--footer", footer]
    if dry_run:
        args.append("--dry-run")
    return _run("build_shot_proof.py", args)


@mcp.tool()
def scan_roster_certs(doc: str = "", scan: str = "", names: str = "",
                      out: str = "", list_only: bool = False,
                      min_side: int = 220) -> dict:
    """从「名册类 docx」按人提取内嵌证件图（学历/资格证/身份证/照片）。

    为什么需要它：公司《XX评估师一览表》《登记卡册》是「汇总表 + 每人一组姓名段与证件图」
    结构，证件图叫 word/media/imageNNN.png，**文件名里没有"毕业证"字样**，
    按文件名 Glob 永远搜不到（实战：某评估师学位证藏在这类册子第 229 段人名之后）。

    doc        单个名册 docx 路径
    scan       或：批量扫描目录（递归 .docx），只报命中
    names      目标姓名，空格分隔（如 "李四 张三"）；缺省=全部人
    out        输出目录（每人一子目录，按序号命名；缺省只统计不落盘）
    list_only  只列出每人图片张数，摸清结构用（需配合 doc）
    min_side   证件图最小边长像素，默认 220（过滤图标/印章小图）

    返回 JSON：{docs_checked, docs_with_hits, hits:{姓名:[{doc,count,sizes}]}}
    """
    args = []
    if doc:
        args += ["--doc", doc]
    if scan:
        args += ["--scan", scan]
    if names:
        args += ["--names"] + names.split()
    if out:
        args += ["--out", out]
    if list_only:
        args.append("--list")
    if min_side:
        args += ["--min-side", str(min_side)]
    if not args:
        raise ValueError("必须给 doc 或 scan")
    return _run("scan_roster_certs.py", args)


@mcp.tool()
def personnel_pool(cert: list = None, social_dir: str = "", social_names: str = "",
                   need: list = None, out: str = "") -> dict:
    """人员「三证交叉池」测算：证书名册 × 社保证件 求交集，按门槛判够不够满档。

    为什么需要它：评分表常把人员拆成多档（如 房地产估价师≥10人=5分 /
    土地估价师≥7人=5分 / 资产评估师≥5人=3分）。只看证书数量会虚高（持证≠在本单位在缴），
    只看社保会漏掉持证人。两者交集才是"能进评分材料"的人数。

    cert         证书类别=名册文件，可重复（.docx 取正文短段落；.txt/.csv 每行一姓名）
                 如 ["房地产估价师=D:/..002-02-01房地产估价师证书.docx", ...]
    social_dir   社保证件目录（文件名即姓名，自动去 0000/(1) 后缀）
    social_names 或直接给姓名（逗号分隔），与 social_dir 二选一
    need         门槛：证书类别=人数，可重复，如 ["房地产估价师=10","土地估价师=7"]
    out          结果 JSON 输出路径

    同时做「名单人数校验」：文件名自带"共N人"与实际抽出人数不一致会告警——
    位图版名册常有已删除人员的姓名残留（实测文件写71人、正文抽出74人）。

    ★从名册取证件图时必须按段落锚点（2026-12-03 实测错位）：
    名册 docx 的"姓名段 → 图段"会跨页错位，实测"某某"段后紧邻的图实际属于"某某"。
      · 正确：定位姓名段索引 → 只收其后**紧邻连续图段**（遇下一姓名段即停）
      · 禁止：按 imageNNN 序号顺推（序号与归属无关）
      · "证件图只有 1 张"多数是**正反面拼接件**，不是缺件。宽高比判据：
        登记卡 0.71 且宽>1500 ／ 身份证分列 1.2–1.9 且宽<1200 ／ 拼接件 0.7–0.95 纵长300–900px
      · 抽完**必抽 3–5 人**打开图做"姓名+身份证号"逐位比对
      · 顺带判容量：名册汇编常 70–80MB，技术文件上限常 40–60MB → 整册装必超限，
        只摘本包实际使用的 6–8 人（约 8–10MB）。详见 references/ledger-vs-evidence.md

    返回各类持证数、证书+社保交集数、多类全交集名单（含三证齐全池）、门槛满足判定与余量。
    用法与判读见 references/personnel.md「社保是两件套」与 references/personnel-add-workflow.md。
    """
    args = []
    for item in (cert or []):
        args += ["--cert", item]
    if social_dir:
        args += ["--social-dir", social_dir]
    if social_names:
        args += ["--social-names", social_names]
    for item in (need or []):
        args += ["--need", item]
    if out:
        args += ["--out", out]
    if not args:
        raise ValueError("至少给 cert 或 social_dir/social_names")
    return _run("personnel_pool.py", args)


@mcp.tool()
def verify_social_security(dir: str, target: str, name_regex: str = "",
                           ocr: bool = False, out: str = "") -> dict:
    """社保个人明细「逐张验真」：判断每份证明是否真的覆盖目标月份。

    为什么需要它：目录叫"9月社保"不代表人人缴到 9 月——实测 5 人空表/未缴
    混在齐全的文件名里（空表合计 0.00、有人只缴到 7 月）。**文件存在 ≠ 有效在缴**。

    dir         社保文件目录（递归，pdf/jpg/png）
    target      目标月份 YYYY-MM（如 2026-09）
    name_regex  只检查文件名匹配该正则的（如 "^李四"）
    ocr         图片或无文本层 PDF 时启用 OCR（rapidocr 离线，约 7s/份，建议只对关键人开）
    out         结果 JSON 输出路径

    判定四态：OK / EMPTY（空表或 0 缴费）/ MISSING（最新月份早于目标）/ UNKNOWN（需人工看图）。
    返回脚本 stdout（含分人判定表）；结果同时写入 out。
    """
    args = ["--dir", dir, "--target", target]
    if name_regex:
        args += ["--name-regex", name_regex]
    if ocr:
        args.append("--ocr")
    if out:
        args += ["--out", out]
    return _run("verify_social_security.py", args)


@mcp.tool()
def make_letter(spec: str, out: str = "", dry_run: bool = True,
                check: bool = True, fit_seal: bool = True,
                seal_above: float = 0) -> dict:
    """往来函/报送函改写生成：以历史同型函为版式底版，只换内容，页眉 LOGO、
    页脚页码、红色印章浮动图原样继承。

    为什么需要它：往来函每个项目都要发一份，手工改必出六类事故——红章被改小/删掉、
    落款被挤到第 2 页、删段后改落款报索引错、旧项目名与互斥事项词（线上标残留
    "密封/邮寄"）漏删、**锚点段文字残留**（浮动章所在的段落本身带着旧函某条正文，
    新函会多出一行旧内容）、**锚点后的旧落款杂物残留**（"联系方式：…邮箱…"段）。
    脚本把这六类固化为默认行为；红章位置还会自动校准（positionV 按段落锚定，
    正文一变它就顶出页底/压住正文）。

    spec   JSON 文件路径或内联 JSON：
             {"template":"历史函.docx", "out":"往来函（XX 事项）.docx",
              "to":"总公司研究发展中心：", "intro":["…"],
              "sections":[{"title":"一、盖章要求","items":["1.…","2.…"]},
                          {"title":"四、手持件","items":["1.…"],"page_break":true}],
              "closing":["…"], "sign_unit":"某某评估…天津分公司",
              "sign_contact":"",            # 留空=删该行（章大时会遮电话）
              "date":"二〇二六年十一月十日",
              "unit_space_before":60,       # 落款段前留白(pt)，给章腾上方空间
              "layout":{"line_spacing":1.15},
              "seal":{"keep":true,"auto_fit":true,"seal_above":105,"v_offset":0},
              "clean":{"anchor":true,"stray_drop":["@","邮箱"]},
              "checks":{"must":["…"],"forbid":["旧项目名","旧项目编号"]}}
    out    输出 docx（覆盖 spec.out）
    dry_run 先看段落清单不落盘（默认 true，先看再实跑）
    check  生成后导 PDF 校验：页数（>2 页 FAIL）、章越界、章压正文（gap<4pt FAIL）、
           末页孤页告警、must 缺失 / forbid 命中、章尺寸真实比对
    fit_seal 章位自动校准（默认 true）：实测落款 y，迭代调 v_offset 至
           "章顶≈落款顶-seal_above"；**只移位置，绝不动 wp:extent**
    seal_above 章顶距落款顶磅数（0=用 spec.seal.seal_above，缺省 105）

    返回 {ok, saved, clean:{anchor_text_cleared,stray_dropped,stray_found},
    seal_extent:{template,out}, seal_fit:[…], pdf_check:{pages,unit_y,seal_bbox,
    last_body_bottom,last_page_chars}, seal_body_gap, word_check:{…}, warnings, fail}
    """
    args = ["--spec", _resolve_json_file(spec, "letter")]
    if out:
        args += ["--out", out]
    if dry_run:
        args.append("--dry-run")
    if not fit_seal:
        args.append("--no-fit-seal")
    if seal_above:
        args += ["--seal-above", str(seal_above)]
    if check and not dry_run:
        args.append("--check")
    return _run("make_letter.py", args)


@mcp.tool()
def letter_table_swap(spec: str, out: str = "", dry_run: bool = False,
                      no_pdf: bool = False) -> dict:
    """表格式往来函换内容（退保证金/退款申请/费用请款）：换项目名、金额、时间、单位，
    红章与版式原样继承，并自动解决"改字后表格断行"。

    与 make_letter 的分工：make_letter 管**叙述型**往来函（to/intro/sections/closing）；
    本工具管**表格式**（正文只有一个六列表：项目/业务员/金额/时间/单位），
    套用历史同型函时只换表格与首句。

    为什么需要它（2026-11-25 甲项目→乙单位、某化工集团两次实测）：这类函看着"只改几个字"，必踩三坑——
      1) **改字后表格莫名断行**：模板若 tblW=auto + tblLayout 缺省，Word 按新文字重排列宽，
         '2026-11-4' 换成 '2026-11-23 17:04' 后日期列被压窄，在连字符处断成
         '2026-11-' / '23 17:04'。**只改 gridCol 无效**；必须 tblLayout=fixed + 逐格 tcW(dxa)。
         注意：模板 tcW 常常已是**具体 dxa**（不是 auto），只匹配 auto=0 会让 widths 静默失效
         （某化工集团实测：gridCol 改成 2180，PDF 里公司名还是每行 4 个字）。
      2) **红章被顺手改坏**：章图 wp:extent 与锚点 positionH/V 一律零改动，脚本字节级比对。
      3) **替换命中 0 却被误读成"模板没有这句"**：文本可能位于一个长 run 的**中间**。
         现支持三级：整节点相等 → 节点内子串 → 跨 run 时报错并列出候选整段原文。

    repl 的 old 只要在该 <w:t> 内唯一即可，可比整句短（如只写单位名或"2026年11月23日17:04"）；
    命中数仍必须 == count，不等直接中止。

    列宽自动算法（三层）：hard=最长不可断原子串（'2026-11-23'/'5000.00'，铁律不让）→
    soft=中文列每行至少 min_cn_per_line 个字（默认 6，表头按 3 字算，防止长单位名被压成
    每行 4 字的竖条）→ want=整段单行。空间不足时以 hard 为底按 (soft-hard) 比例分配。
    字号默认从模板 styles.xml 实测（表格单元格常不写 rPr，想当然按 10.5pt 会把日期列算窄）。

    spec  JSON 路径或内联 JSON：
            {"template":"历史函.docx", "out":"往来函（XX 事项）.docx",
             "repl":[{"old":"打款时间","new":"退款时间","count":1},
                     {"old":"5000.00","new":"200.00","count":2},   # 明细+合计两处
                     {"old":"2026-11-4","new":"2026-11-23","count":1}],
             "table":{"min_pad_twips":240,"min_cn_per_line":6},  # 可选；widths 给了就照抄
             "checks":{"must":["某中标单位"],"forbid":["某项目","5000"]}}
    说明：checks 的 must/forbid 在 PDF 文本上按**去空白归一化**比对，中文长词被换行切开不会误报。
    out     输出 docx（覆盖 spec.out）
    dry_run 只核对替换点是否唯一，不落盘
    no_pdf  不导 PDF 做断行校验（默认导）

    返回 {ok, repl:[{old,new,hits,expect,ok}], font_pt_detected, table:{widths,
    fixed_layout,tcw_set,cells_expected,per_col:[{width,cn_per_line}]}, seal_unchanged,
    pdf:{pages,fail}, saved, fail[], warn[]}
    per_col 的 cn_per_line < 5 说明该列被压成竖条，回头调 widths 或 min_cn_per_line。
    """
    args = ["--spec", _resolve_json_file(spec, "letter_table")]
    if out:
        args += ["--out", out]
    if dry_run:
        args.append("--dry-run")
    if no_pdf:
        args.append("--no-pdf")
    return _run("letter_table_swap.py", args)


@mcp.tool()
def extract_docx_images(doc: str, out: str = "", ranges: str = "",
                        keywords: str = "", names: str = "",
                        list_only: bool = False,
                        keep_horizontal: bool = False,
                        max_width: int = 1400, quality: int = 84,
                        contact_sheet: str = "", prefix: str = "") -> dict:
    """从 Word 源按「段落区间 / 关键词章节 / 姓名」提取内嵌原图（证照、资质、排名页）。

    为什么需要它：历史标书里的营业执照/备案证明/制度全文/资质证书/排名截图都是内嵌图
    （word/media/imageNNN.jpeg）。截图必然失真、PDF 渲染是二次压缩，**只有直接取 rId
    对应的 image part 才是原件**。本工具默认处理三个坑：
      1) 人员登记卡每人 3 张图，第 2/3 张是**身份证正反面** → 按宽高比自动剔除；
      2) 证照有时是拍照/裁切件（如 1729×1467）→ 宽高比落在 0.9–1.45 时告警"疑似被裁"；
      3) 大文件（169MB/1200 段）先摸结构 → list_only 输出「段落索引+样式+图片数+文本」。

    doc             源 docx 路径
    out             输出目录（缺省=不落盘，仅 list_only 模式可省）
    ranges          段落区间，如 "174-182,905-916"（推荐：先 list_only 定位）
    keywords        关键词，取「命中标题 → 下一个同级标题」之间的全部图，如 "营业执照 探矿权"
    names           按姓名切节（名册类文件），空格分隔
    list_only       只输出结构清单（段落索引/样式/图片数/文本前70字），不落盘
    keep_horizontal True=保留身份证类横版图（默认 False 剔除）
    max_width       单图宽上限像素，默认 1400（再低证号会糊）
    quality         JPEG 质量，默认 84
    contact_sheet   缩略图墙输出路径（缺省自动生成 _check_<目录名>.jpg，一次目检完）
    prefix          输出文件名前缀，如 "2023_p" → 2023_p01.jpg

    返回 JSON：{ok, saved, skipped, total_images_in_doc, files[], skipped_detail[], warnings[], contact_sheet}
    """
    args = ["--doc", doc]
    if out:
        args += ["--out", out]
    if ranges:
        args += ["--ranges", ranges]
    if keywords:
        args += ["--keywords", keywords]
    if names:
        args += ["--names", names]
    if list_only:
        args.append("--list-only")
    if keep_horizontal:
        args.append("--keep-horizontal")
    if max_width:
        args += ["--max-width", str(max_width)]
    if quality:
        args += ["--quality", str(quality)]
    if contact_sheet:
        args += ["--contact-sheet", contact_sheet]
    if prefix:
        args += ["--prefix", prefix]
    return _run("extract_docx_images.py", args)




@mcp.tool()
def toc_scope(doc: str, fix: bool = False, verify: bool = False) -> dict:
    """检查/修复"手工内容误落在 TOC 域内部"的隐形坑。

    症状：文档里手工插的表格或说明段，排版看着在目录下方，但只要在 Word 里点
    "更新目录"或按 F9，这些内容整块被清空重建 —— 表格数少 1、页码域变空。

    根因：TOC 是 fldChar 域，手工内容落在了它的"结果区"内部。目录条目自身的
    PAGEREF 是嵌套的、各自闭合的域，所以**不能用 fldChar 深度归零定位 TOC 结束**，
    必须从 instrText 含 TOC 的段开始单独追踪。

    修复：不搬内容，而是把纯 w:fldChar end 段前移到目录最后一条之后，
    让域在目录末条闭合。

    doc     源 docx 路径
    fix     执行修复（会先备份 *_before_tocfix.docx）
    verify  用 Word COM 更新目录两轮，校验表格数恒定（需 pywin32）

    返回 {exit_code, stdout, stderr}；exit_code=1 表示域内有表格或结构异常。

    用法建议：先 fix=False 诊断 → 有问题再 fix=True → 最后 verify=True 复核。
    """
    args = ["--doc", doc]
    if fix:
        args.append("--fix")
    if verify:
        args.append("--verify")
    if not fix and not verify:
        args.append("--diagnose")
    return _run("fix_toc_field_scope.py", args)


@mcp.tool()
def blank_signatures(doc: str, dry_run: bool = True, width: int = 10,
                     check: bool = False) -> dict:
    """把法人/被授权人签名栏改为下划线留空（不写具体姓名）。

    规则：
      ✓ 「投标人代表签字：」「法定代表人签字、盖章：」「法定代表人或授权代表（签字）：」
        → 标签+冒号 + 带 w:u single 的全角空格×width
      ✓ 冒号后已打印姓名（如"投标人代表签字：张三"）→ 删掉姓名
      ✗ 授权书正文填空条款（"我__系__的法定代表人"）→ 保留不动（招标原文格式）
      ✗ 「单位（盖章）：公司全称」→ 保留（只盖章不签名）
      ✗ 登记表"签字"空单元格 → 不动

    为什么用 w:u 而非打 ＿＿＿：全角下划线字符打印线条偏粗、与正文基线不齐；
    原生下划线属性与字体同步，打印更像正式表格。

    doc      源 docx 路径
    dry_run  只列清单不修改（默认 True，务必先看一眼）
    width    下划线宽度（全角空格个数），默认 10 ≈ 10 字符宽，够手写
    check    只校验有无残留（冒号后仍有实字 = 未处理），exit_code=1 表示有残留

    返回 {exit_code, stdout, stderr}
    """
    args = ["--doc", doc]
    if check:
        args.append("--check")
    elif dry_run:
        args.append("--dry-run")
    if width:
        args += ["--width", str(width)]
    return _run("blank_signature_slots.py", args)


@mcp.tool()
def check_tax_amount(pdf: str, month_only: bool = False, exclude_social: bool = True) -> dict:
    """从完税证明 PDF 逐项求和，并与"金额合计（大写）"互校。

    为什么需要：换期时最容易错的是金额而不是图片。实测踩坑——把税种行与社保行
    一起正则求和得 778,035.14，而 PDF 大写是「叁拾捌万玖仟零壹拾柒元伍角柒分」
    = 389,017.57。**只加税种行、撇开社保行**才对。

    pdf             完税证明 PDF 路径
    month_only      只统计单月（用于"其中 N 月单月缴纳税款 X 元"那句）
    exclude_social  排除社保类项目（默认 True；社保另有参保证明，不可混算）

    返回 {ok, total, items:[{tax,period,amount}], chinese_amount, match}

    输出后务必人工再渲一页 PDF 目视核对数字。
    """
    import re

    try:
        import pymupdf
    except ImportError:
        return {"ok": False, "error": "需要 pymupdf"}

    if not os.path.exists(pdf):
        return {"ok": False, "error": f"文件不存在: {pdf}"}

    doc = pymupdf.open(pdf)
    text = doc[0].get_text()
    doc.close()

    SOCIAL_KW = ('社会保险', '社保', '养老', '医疗', '失业', '工伤', '生育')
    # 合计行必须排除，否则重复计数：PDF 里合计占两行
    #   [36] 金额合计（大写）
    #   [37] 叁拾捌万玖仟零壹拾柒元伍角柒分
    #   [38] ¥389017.57          ← 这行才是数字合计，不能当项目
    TOTAL_KW = ('合计', '小计', '共计', '总额')
    NUM = re.compile(r'¥\s*([\d,]+\.\d{2})')
    CN_NUM = re.compile(r'[零壹贰叁肆伍陆柒捌玖拾佰仟万亿]+元')
    PERIOD = re.compile(r'\d{4}-\d{2}-\d{2}\s*至\s*\d{4}-\d{2}-\d{2}')

    lines = [l.strip() for l in text.split('\n') if l.strip()]
    items = []
    declared = None
    cn_amount = None
    cur_tax, cur_period = None, None
    in_total_block = False

    for ln in lines:
        # 进入合计块：其后的大写/¥数字都是合计，不是税种项
        if any(k in ln for k in TOTAL_KW):
            in_total_block = True
            cur_tax, cur_period = None, None
            continue
        if in_total_block:
            if CN_NUM.search(ln) and cn_amount is None:
                cn_amount = ln.strip()
                continue
            m2 = NUM.search(ln)
            if m2 and declared is None:
                declared = float(m2.group(1).replace(',', ''))
                continue
            # 合计块里其他行（备注/盖章等）忽略
            if '备' in ln or '注' in ln or '税务机关' in ln or '盖章' in ln:
                in_total_block = False
            continue

        if PERIOD.search(ln):
            cur_period = re.sub(r'\s+', '', ln)
            continue
        m = NUM.search(ln)
        if m:
            amt = float(m.group(1).replace(',', ''))
            if exclude_social and cur_tax and any(k in cur_tax for k in SOCIAL_KW):
                cur_tax, cur_period = None, None
                continue
            items.append({"tax": cur_tax or '?', "period": cur_period or '?', "amount": amt})
            cur_tax, cur_period = None, None
            continue
        # 税种名行：不含数字、不是表头
        if not re.search(r'\d', ln) and len(ln) <= 12 and ln not in (
                '税种', '税务机关', '纳税人名称', '纳税人识别号',
                '税款所属时期', '入（退）库日期', '实缴（退）金额', '填发日期'):
            cur_tax = ln

    total = round(sum(i['amount'] for i in items), 2)
    match = (declared is not None and abs(total - declared) < 0.01)

    return {
        "ok": True,
        "pdf": os.path.basename(pdf),
        "items": items,
        "count": len(items),
        "total": total,
        "declared_total": declared,
        "chinese_amount": cn_amount,
        "match": match,
        "status": ("✓ 逐项和与PDF合计一致" if match else
                   ("⚠️ 不一致：逐项和 %.2f vs PDF合计 %s" % (total, declared)
                    if declared is not None else
                    "⚠️ 未识别到PDF合计行，请目视核对")),
    }


@mcp.tool()
def place_images_by_anchor(doc: str, spec: str, out: str = "",
                           dry_run: bool = True) -> dict:
    """按锚点文本把一批图片逐张插入 docx（一图一页），带页数自校验。

    与 insert_images 的分工：insert_images 适合少量图、走 editorsdk 实时可见；
    本工具适合**成批**入册（几十上百张扫描页），纯 python-docx 改文件、不依赖编辑器，
    一次进程完成全部插图，速度快且不会中途断。

    典型场景（2026-11-13 某国企单位资质入册：6 处占位 / 103 张图 / 一家审计报告 28 页）：
      - 占位符「（此处插入营业执照副本复印件…）」→ 连插 3 张，插完删掉占位段
      - 正式条目标题「4、《军工涉密…备案证书》」→ 插 1 张，标题保留
      - 「（一）2023年度企业财务报告」→ 连插 28 页

    spec（JSON 文件路径或内联 JSON）:
      {"max_height_cm": 23,
       "jobs": [
         {"anchor": "（此处插入营业执照副本复印件", "match": "startswith",
          "drop_anchor": true, "images": ["src/a.png","src/b.png"]},
         {"anchor": "4、《军工涉密业务咨询服务安全保障条件备案证书》",
          "drop_anchor": false, "images": ["src/c.jpg"]}
       ]}
      match: startswith(默认) | contains | exact
      drop_anchor: 占位符传 true（插完删掉）；正式标题传 false

    doc      源 docx（就地改或 out 另存）
    spec     插图清单 JSON
    out      输出路径（缺省=就地改；建议先另存再改）
    dry_run  只演算不落盘（默认 True：先看锚点命中与每张图的排版尺寸）

    排版四条约束已内置：首行缩进归零、宽度取 section 版心、超 23cm 按高反算、
    先插图后删锚点段。

    页数自校验：返回 page_expectation 给出「新页数应 ≈ 原页数 + N」，
    转 PDF 后 ComputeStatistics(2) 核对；不符即有图被挤同页或溢页留白。

    返回 {ok, mode, body_width_cm, images_before, images_after, inserted,
          page_expectation, plan[]}
    """
    args = ["--doc", doc, "--spec", _resolve_json_file(spec, "images")]
    if out:
        args += ["--out", out]
    if dry_run:
        args.append("--dry-run")
    return _run("place_images_by_anchor.py", args)


@mcp.tool()
def copy_block(src: str, dst: str, h1: str = "", h2: str = "", h3: str = "",
               range: str = "", after_h2: str = "", after_h1: str = "",
               out: str = "", dry_run: bool = True, list_only: bool = False) -> dict:
    """跨 docx 整块复制（保留原生表格/合并单元格/图片），自动修复三大坑。

    为什么需要它：直接把源文档的 XML 拷进目标文档，必须同时处理三件事，
    少做一件 Word 就报「文件已损坏」：
      ① PAGEREF 域——源目录域的 instrText 指向源 TOC 书签，目标无此书签
      ② 超链接 rId——w:hyperlink 的 r:id 指向源文档外部关系，目标无此关系
      ③ 图片挂载 + docPr 重号——图片必须走 get_or_add_image 注册进 rels 图，
         且 docPr id 全局唯一（deepcopy 会带入源 id 造成重复）

    ⚠️ 血泪教训（2026-11-16，排查 6 轮）：后处理（anchor 转 inline、docPr 重编号）
    **只能作用于本次新增的块**。若遍历整个 body，会把原文档 510 张图的 docPr 全部换号、
    把页眉 LOGO / 红章的浮动图转成内联，直接导致 557 页的定稿打不开。
    本工具已内置 scope 限制，请勿改成全文遍历。

    典型用法：
      # 1) 先摸底源文档结构（段落索引/样式/图片数/文本前70字）
      copy_block(src="国弘投标文件.docx", dst="", list_only=True)

      # 2) 复制某个 H2 小节，插到目标某 H2 小节之后
      copy_block(src="国弘投标文件.docx", dst="某国企单位定稿.docx",
                 h2="内部控制制度", after_h2="关于委托方企业规模的说明", dry_run=False)

      # 3) 复制 H1 整章（自动跳过 H1 标题本身，保留其下全部 H2 与图片）
      copy_block(src="...", dst="...", h1="机构执业资格证书", after_h2="十二、荣誉、资质证书与其他材料")

      # 4) 精确段落区间（配合 list_only 定位）
      copy_block(src="...", dst="...", range="171-174", after_h2="...")

    参数：
      src          源 docx
      dst          目标 docx（就地改；用 out 另存）
      h1/h2/h3     源文档中要复制的标题（三选一）
      range        源文档段落区间 "起-止"（含止）
      after_h2     插入到目标哪个 H2 小节的**末尾**（推荐，最不易插错位置）
      after_h1     插入到目标哪个 H1 标题之后
      out          另存路径（缺省就地改 dst）
      dry_run      True=只列将复制什么，不写盘
      list_only    只输出源文档结构清单

    返回 JSON：{ok, range, stats{blocks,images,fields_removed,hyperlinks_unwrapped,
                anchors_fixed,docpr_renumbered}, warnings[]}
    """
    args = ["--src", src]
    if dst:
        args += ["--dst", dst]
    if list_only:
        args.append("--list")
    if h1:
        args += ["--h1", h1]
    if h2:
        args += ["--h2", h2]
    if h3:
        args += ["--h3", h3]
    if range:
        args += ["--range", range]
    if after_h2:
        args += ["--after-h2", after_h2]
    if after_h1:
        args += ["--after-h1", after_h1]
    if out:
        args += ["--out", out]
    if dry_run:
        args.append("--dry-run")
    return _run("copy_block.py", args)


@mcp.tool()
def swap_inline_image(doc: str, image: str, out: str = "",
                      slot: int = 1, after_text: str = "",
                      width_emu: int = 0, keep_aspect: bool = True,
                      dry_run: bool = False) -> dict:
    """docx 内置图片「换图」：只换字节，不动版式，浮动红章几何一字节不改。

    为什么需要它：往来函/证明册里的凭证图（汇款回单、验票截图、发票截图）换项目就要换。
    手工删图再插图必踩四个坑——① 删掉 inline 段后全文上移，**浮动红章跟着自己的锚点段
    走**，落款与章的相对关系被打乱；② 重插会按像素落默认尺寸，与原来的满版宽不一致；
    ③ 新旧图长宽比不同却沿用旧 extent，图上被压扁；④ 图片格式换了但 content type 没换，
    Word 报"图片无法显示"。

    本工具只做三件事：定位那张 inline 图 → 换部件字节（必要时转成旧部件同格式，避免
    ④）→ 按新图长宽比重算 cy。落盘后回读断言红章 extent/posV/posH 全部未变。

    doc         源 docx
    image       新图（png/jpg 均可，与旧图格式不同会自动转换）
    out         输出路径（缺省=源文件名+"_换图"）
    slot        第几个 inline 图（1 起；文档通常只有 1 张凭证图）
    after_text  更稳的定位法：按紧邻上文匹配，如 "汇款凭证"（优先于 slot）
    width_emu   显示宽度（EMU，0=沿用旧值 5274310≈415pt 即满版）
    keep_aspect True=按新图长宽比重算高度（默认，别关）
    dry_run     只看定位与新旧尺寸，不落盘

    返回 {ok, slot, part, old{cx,cy,bytes}, new{cx,cy,px,pt}, seal, seal_after,
    seal_unchanged, extent_readback, saved}
    """
    args = ["--doc", doc, "--image", image]
    if out:
        args += ["--out", out]
    if slot:
        args += ["--slot", str(slot)]
    if after_text:
        args += ["--after-text", after_text]
    if width_emu:
        args += ["--width-emu", str(width_emu)]
    if not keep_aspect:
        args.append("--no-keep-aspect")
    if dry_run:
        args.append("--dry-run")
    return _run("swap_inline_image.py", args)


@mcp.tool()
def outlook_mail(to: str, subject: str, body: str = "", body_file: str = "",
                 cc: str = "", bcc: str = "", attach: str = "",
                 account: str = "qq.com", mode: str = "draft", html: bool = False,
                 display: bool = True, wait: int = 40, dry_run: bool = True) -> dict:
    """用本机 Outlook 发信 / 存草稿，附件走**本地路径**（不受 base64 内联限制）。

    什么时候用它：要给招标代理/采购人回信并附回单、登记表、发票截图等扫描件时。
    邮箱类连接器（QQ邮箱 MCP 等）只收 base64 内联附件，几十 KB 的图要逐字节誊写，
    实际不可行；Outlook COM 直接读盘，附件大小只受邮箱服务端限制。

    四个已固化的坑：
      ① SendUsingAccount 在草稿上不持久（读回 None），而 Outlook 默认账号往往是
         **另一个邮箱** —— 所以必须显式给 account，发送前重新指定；否则从错误地址发出。
      ② Send() 返回 ≠ 已发出：邮件先落「发件箱」，SMTP 未提交时 Sent=False 一直挂着。
         本工具轮询发件箱，卡住时自动用 SyncObjects 催一次（ns.SendAndReceive 对
         IMAP 账号会报"你必须注册到电子邮件服务"）。
      ③ 草稿模式人工点发送前，必须确认窗口里的「发件人」是本账号。
      ④ 「已发送」对 IMAP 是异步归档，条数不涨 ≠ 没发出；最终以服务器 sent 目录为准。

    to/cc/bcc   收件人（多个用逗号或分号分隔）
    subject     主题（回复类建议 "Re: 原主题"）
    body/body_file  正文；body_file 优先（避免命令行转义中文）
    attach      附件绝对路径，多个用英文分号 ";" 或换行分隔
    account     发件账号子串，如 "qq.com" / "tjicpa"；不匹配会直接报错并列出全部账号
    mode        draft=存草稿（可弹窗复核）｜send=直接发
    html        正文按 HTML 发送
    display     draft 模式下是否弹窗（False=静默入库）
    wait        send 模式轮询发件箱的秒数
    dry_run     True=只校验账号/附件并回显计划（默认先演练）

    返回 {ok, from, to, subject, attachments[], mode, outbox_left, sent_before/after,
    manual_sync_calls, error?, note}
    """
    args = ["--to", to, "--subject", subject]
    if body:
        args += ["--body", body]
    if body_file:
        args += ["--body-file", body_file]
    if cc:
        args += ["--cc", cc]
    if bcc:
        args += ["--bcc", bcc]
    for p in [x.strip() for x in (attach or "").replace("\n", ";").split(";") if x.strip()]:
        args += ["--attach", p]
    if account:
        args += ["--account", account]
    args += ["--mode", mode]
    args += ["--wait", str(wait)]
    if html:
        args.append("--html")
    if not display:
        args.append("--no-display")
    if dry_run:
        args.append("--dry-run")
    return _run("outlook_mail.py", args)


@mcp.tool()
def pic_layout(doc: str, out: str = "", center: bool = True, no_indent: bool = True,
               landscape: bool = False, kw_from: str = "", kw_to: str = "",
               dry_run: bool = True) -> dict:
    """图片段落排版治理 + 就地转横向节（竖版册子里插几页横版页）。

    三个动作可独立或组合使用：
      center     含图段统一 `jc=center`（图片在版心内水平居中）
      no_indent  含图段 `firstLine`/`firstLineChars` **双归零**
                 —— 只归零 firstLine 在中文文档无效（firstLineChars 优先级更高）；
                 不归零则"居中"后图片整体右移，看起来仍不居中
      landscape  把 kw_from ~ kw_to（不含）之间的内容切成 A4 横向节

    **什么时候该转横版**：内容宽度需求 > 竖版版心宽（415pt）。
    整页网页截图、宽表、横向扫描件典型。横版版心 714.9×487.3pt，宽 1.7 倍。

    三个已固化的坑：
      ① sectPr 语义是"**在此处结束本节**"，必须挂在该节**最后一个段落**上。
         挂错一段 → 标题留在上一节末页、图落到下一节首页，**标题与图分家且归属错**。
         排查"图片内容与标题对不上"时，先查 sectPr 位置，别怀疑图片贴错。
      ② 收尾段若同时带 `pageBreakBefore` + 内嵌 sectPr → Word 先分页再分节，
         标题独占一页、图跑到再下一页。**收尾段必须去掉 pageBreakBefore**。
      ③ 只改 sectPr 不改图片尺寸 = 横版页里一张小图居中，等于白转。
         图片尺寸另用 insert_images / doc.inline_shapes[i].width 处理。

    返回 {ok, center, no_indent, landscape, landscape_range{from_idx,to_idx,
    portrait_on,landscape_on,pbb_removed}, warnings[]}
    —— `center/no_indent` 是实际改动段数（0 表示本来已合规，可安全重复跑）。
    """
    args = ["--doc", doc]
    if out:
        args += ["--out", out]
    if center:
        args.append("--center")
    if no_indent:
        args.append("--no-indent")
    if landscape:
        args.append("--landscape")
        if kw_from:
            args += ["--from", kw_from]
        if kw_to:
            args += ["--to", kw_to]
    if dry_run:
        args.append("--dry-run")
    return _run("pic_layout.py", args)


@mcp.tool()
def p2p_fill(doc: str, spec: str, out: str = "", dry_run: bool = True) -> dict:
    """填写商务/技术要求点对点应答表（分组行保留 + 自动补行 + 跨页表头）。

    为什么不能用普通 table_fill：这两张表是「**分组行 ⊗ 应答行**」的复合结构。
    分组行（如「（一）报价要求」）是单格 gridSpan=全列，不是数据行——
    往里填应答是错的，拿它当模板复制会把整行合并带过去。本工具按分组行切段重建。

    spec（JSON 文件路径或内联 JSON）：
      {
        "table": "招标要求",          # 定位表格：任一表头文字特征（也可是"用户单位名称"）
        "groups": [
          {"title": "（一）报价要求",  # 已存在的分组行文字；留空则不加分组行
           "rows": [["1.1\\n1.2", "招标要求…", "投标应答…", "无偏离", "备注"], …]},
          …
        ],
        "tblHeader": true,            # 表头设跨页重复（默认 true）
        "widths": [200,1150,1850,750,400,650]   # 可选，pct 列宽，合计须=5000
      }

    **内容铁律（招标文件表注原文）**：技术要求表"项目需求书"应答**必须列出具体数值或内容**，
    只写"符合""满足"等无具体内容表述 → **视为不符合招标文件要求**（不是扣分，是判不符）。
    每条应答至少命中一类：①数值（人数/时限/金额/份数）②制度或文件名 ③执行动作+时点。

    其余细节：
      · 模板预留空行常不够（本次六类只留 8 行、实需 14 条），自动复刻行；
      · 复刻行自动去 `cantSplit`、`trHeight hRule` 改 `atLeast`，防长文本被裁；
      · 单元格内换行用 `<w:br/>`（spec 里写 `\\n` 即可，工具负责转换）；
      · 若一张表含两个分部（列名不同）→ **不要用本工具硬填**，先拆表，
        否则表头的 tblHeader 会把上一个分部的标题串到下一个分部每页
        （把内容错误归类，比排版难看严重）。见 references/p2p-response-and-evidence-tables.md §三。

    返回 {ok, table_index, ncols, filled_rows, total_rows, groups_used,
    groups_missing[], tblHeader, widths, warning?}
    """
    args = ["--doc", doc, "--spec", spec]
    if out:
        args += ["--out", out]
    if dry_run:
        args.append("--dry-run")
    return _run("p2p_fill.py", args)


@mcp.tool()
def verify_cert_name(doc: str, names: str = "", list_only: bool = False,
                     out: str = "", all_images: bool = False) -> dict:
    """证书串人核验：逐张 OCR 持证人姓名，与所在人员小节标题比对。

    **为什么必须跑**：证书放错人时图片尺寸全都正常（宽高比 0.6~0.9 像标准 A4 会员证），
    按尺寸校验的脚本全过，只有 OCR 姓名才查得出来。实测踩过三次：
    张三位置放李四的资评证、王五标题写"正式"实为"见习"、某员工②土估位放房估证。

    names: 空格分隔，只查这些人（留空=全量）
    list_only: 只列人员小节结构与每人图数，不 OCR（先摸结构用）
    all_images: 连横版身份证也 OCR（默认只查竖版证书类 + 社保图，省时间）
    out: 问题图导出目录（便于人工目检）

    判定逻辑：OCR 全文里出现"预期姓名"即 OK；抓到别的姓名判 ★串人；
    同时按小标题（①②③④那行）与证书类型（正式/见习/土估/房估）比对，抓标题与图错配。
    **"无法识别"不等于通过**，必须人工目检。
    """
    args = ["--doc", doc]
    if names:
        args += ["--names"] + names.split()
    if list_only:
        args.append("--list")
    if out:
        args += ["--out", out]
    if all_images:
        args.append("--all")
    return _run("verify_cert_name.py", args)


@mcp.tool()
def fix_table_layout(doc: str, table: int = 0, header_match: str = "",
                     action: str = "report", split_at: int = 0,
                     max_lines: int = 2, font_pt: float = 10.5,
                     min_tw: int = 700, dry_run: bool = True,
                     out: str = "", in_place: bool = False,
                     verbose: bool = False) -> dict:
    """表格版面病批量修复：列宽竖排 / 多组 gridSpan / 整块跳页留白。

    action:
      report  逐表体检（默认；只印有问题的表，--verbose 全印）
      widths  按内容实测重算列宽（短字段列刚性锁定，长文本列允许折行，归一化到版心）
      flow    删 cantSplit、trHeight 改 atLeast、表头 tblHeader+keepNext
      split   按 --split-at 行号把后半搬到新表（表内多组 gridSpan 共存时必须拆）
      all     flow + widths（不含 split，split 需显式给 split_at）

    table 用 1-based 序号；也可用 header_match 按首行表头文本定位。
    **先 action=report 摸清哪张表有病，再 widths/split 逐表处理**；
    实跑前先 dry_run=True 看建议列宽，确认后给 out（默认另存 _fixed.docx）或 in_place。

    判据与坑位见 references/table-and-image-layout.md。
    """
    args = ["--doc", doc, "--action", action,
            "--max-lines", str(max_lines), "--font-pt", str(font_pt),
            "--min-tw", str(min_tw)]
    if table:
        args += ["--table", str(table)]
    if header_match:
        args += ["--header-match", header_match]
    if split_at:
        args += ["--split-at", str(split_at)]
    if dry_run:
        args.append("--dry-run")
    if out:
        args += ["--out", out]
    if in_place:
        args.append("--in-place")
    if verbose:
        args.append("--verbose")
    return _run("fix_table_layout.py", args)


@mcp.tool()
def ref_audit(doc: str, json_out: str = "", max_anchor: int = 40) -> dict:
    """交叉引用体检：索引表"页码全错"的真因诊断（纯读 XML，不开 Word）。

    **别急着改页码数字**。评分索引表/资格审查索引表的页码格多数是 PAGEREF 域，
    手改只改"域缓存"，谁按一次 F9 就变回去。真因通常是：
      ① 域指向的书签打在了别的章节（bk30 锚在"8.不动产登记证书"，却用来显示业绩页码）
      ② 多个不同评分项共用同一书签（bk33 被 7 行共用 → 永远都是同一个页码）
      ③ 页码列里本该是域却是死数字，删页/加页后不跟随

    本工具输出：书签清单（含锚点文字）、每个域的「所在表/行 → 目标书签 / 显示值 / 锚点文字」、
    以及四类判定：
      MISS     引用的书签不存在（导出后显示"错误！未找到引用源"）
      SHARED   同一书签被多个不同主题共用（若确实同节可接受，否则除第一个外都错）
      SUSPECT  锚点文字与该行主题不匹配（需人工确认）
      STATIC   页码列是死数字，不随域更新

    修法（真因层）：给每个主题补独立书签 → 把域 instrText 改指新书签 → 再刷两轮域；
    只改显示值 = 治标不治本。

    exit_code: 0 未发现问题 / 1 有问题需处理。
    """
    args = ["--doc", doc]
    if json_out:
        args += ["--json", json_out]
    if max_anchor != 40:
        args += ["--max-anchor", str(max_anchor)]
    return _run("ref_audit.py", args)


@mcp.tool()
def cert_page_layout(doc: str, action: str = "report",
                     mode: str = "one_per_page", person: str = "",
                     max_w: float = 0.0, max_h: float = 0.0,
                     in_place: bool = False, out: str = "",
                     json_out: bool = False) -> dict:
    """人员资格证明材料排版：一份证明文件一页（尺寸按原图比例算到版心内）。

    治的是三件反复返工的事：
      ① 图太小/太大 —— 按原图宽高比缩到版心内，横版证书 15.5cm 宽就是上限
      ② 两图挤一页 / 一图一页来回改 —— mode 一键切换
      ③ 标题被 pageBreakBefore 甩成孤立页 —— 标题不分页，只给第 2 张起的图加

    action:
      report  体检（默认）：每人证书张数、原图像素/比例、当前显示尺寸、建议尺寸
      apply   实跑：缩图 + 加/清分页

    mode:
      one_per_page  一图一页（默认口径）：整页宽 + 第 2 张起 pageBreakBefore
      two_per_page  两图一页（省页用）：缩到 11.5cm + 清掉全部图段分页

    区间口径：从「序号 姓名」标题段到下一人标题段，取「② 资格证明材料」到「③ …」
    之间的段落为证书区。person 可只处理某人。

    **先 report 看建议尺寸，确认后再 apply**；apply 默认另存 _certlayout.docx，
    给 in_place=True 才覆盖原文件。

    尺寸天花板（版心 15.92x24.62cm，实测）：
      横版证书 比例 0.70-0.74 → 15.5x10.9-11.4cm（宽顶格，下方必留白）
      社保明细表 比例 1.07   → 15.5x16.7cm
      A4 竖版登记卡 比例 1.41 → 13.8x19.5cm（高顶格）

    判据与坑位见 references/heading-level-highlight-and-cert-layout.md §三。
    """
    args = ["--doc", doc, "--action", action, "--mode", mode]
    if person:
        args += ["--person", person]
    if max_w:
        args += ["--max-w", str(max_w)]
    if max_h:
        args += ["--max-h", str(max_h)]
    if in_place:
        args.append("--in-place")
    if out:
        args += ["--out", out]
    if json_out:
        args.append("--json")
    return _run("cert_page_layout.py", args)


@mcp.tool()
def docx_integrity(doc: str, json_out: str = "", fix_orphan_refs: bool = False) -> dict:
    """docx "能不能被 Word 打开"的结构体检（纯读 XML，不开 Word）。

    **专门抓一类 validate_doc 抓不到的致命问题**：python-docx 能读、zip 完整、
    document.xml 能解析、validate_doc 报 FAIL=0，但 Word 弹"文件可能已经损坏"。

    典型成因（2026-12 实测事故）：插分节符时 deepcopy 了文档级 sectPr，连带复制了
    <w:footerReference r:id="rId141"/>；之后为让某节"无页码"取消页脚链接，
    python-docx 删掉了 rels 里的 footer 关系，但复制出的 sectPr 仍引用同一 rId
    → **悬空引用** → Word 判定损坏。

    七条规则：
      R1 悬空关系    sectPr 引用的 header/footer rId 未在 document.xml.rels 中定义（FAIL）
      R2 孤儿引用    引用的 part 在 zip 中不存在（FAIL）
      R3 图片缺失    drawing 的 r:embed 指向不存在的图片 part（FAIL）
      R4 书签失衡    bookmarkStart/End 的 w:id 不成对 → 交叉引用显示"错误!未定义书签"（FAIL）
      R5 docPr 重号  图片 docPr id 重复，能开但导出可能错图（WARN）
      R6 无页脚      某节既无自己的页脚也未继承（封面/目录属正常，正文节则页码缺失）（WARN）
      R7 XML 损坏    某个 part 无法解析（FAIL）

    fix_orphan_refs=True 时删除指向不存在 part 的 header/footer 引用（救"打不开"回"能打开"），
    改前自动备份 <docx>.bak_integrity。

    **什么时候跑**：插/删分节符之后、调用 footer.is_linked_to_previous 之后、
    改页码体系之后、以及"Word 报文件损坏但所有校验都过"的时候。

    exit_code: 0 通过 / 1 有问题。
    """
    args = ["--doc", doc]
    if json_out:
        args += ["--json", json_out]
    if fix_orphan_refs:
        args.append("--fix-orphan-refs")
    return _run("docx_integrity.py", args)


@mcp.tool()
def fit_images_to_page(doc: str, fit: bool = False, fix_indent: bool = False,
                       line_single: bool = False, report: bool = False,
                       from_text: str = "", to_text: str = "",
                       width: float = 0.0, max_height: float = 0.0,
                       reserve: float = 2.0, out: str = "") -> dict:
    """全册图片按版心等比铺满 —— 一次治三类"图片显小 / 被推下页"病。

    **三个连环坑（2026-12 水务入库实测）**：
      ① 只改 wp:extent 不改 pic:spPr/a:ext → Word 仍按原尺寸显示（"脚本跑完图没变大"）
      ② 图片段落带负缩进 w:ind left/right=-336 → 段落宽度超版心 → Word 判定装不下
         → **整段推到下一页**，症状是"标题孤零零占一页、图在后面"或标题页整页空白
      ③ 图段落行距 1.5 倍 → 20cm 的图实际占 30cm，一页必然放不下

    四个动作可组合：
      fit=True          按版心等比缩放（**自动同步 a:ext**）
      fix_indent=True   清掉图段落的负缩进
      line_single=True  图段落行距 1.0、段前段后归零
      report=True       只报告不写盘（不传任何动作时默认即 report）

    尺寸：width=0 → 版心宽-0.2cm；max_height=0 → 版心高-reserve。
    reserve 是给图上方标题预留的高度：只有一行小标题用 2.0，有章标题+条件原文用 5.0。

    **图片显小时先算版心，不要直接缩图**：版心 = 页宽-左右边距。Word 默认边距 3.17cm
    → 版心 14.66cm → 图最多 14.6cm，永远铺不满 A4。改边距到 2.2cm → 版心 16.6cm。
    改边距前必须问用户（有些项目招标文件规定版式）。

    from_text/to_text 可限定只处理某章（如 from_text="3.2 " to_text="（四）"）。
    """
    args = ["--doc", doc]
    if fit:
        args.append("--fit")
    if fix_indent:
        args.append("--fix-indent")
    if line_single:
        args.append("--line-single")
    if report or not (fit or fix_indent or line_single):
        args.append("--report")
    if from_text:
        args += ["--from", from_text]
    if to_text:
        args += ["--to", to_text]
    if width > 0:
        args += ["--width", str(width)]
    if max_height > 0:
        args += ["--max-height", str(max_height)]
    if reserve != 2.0:
        args += ["--reserve", str(reserve)]
    if out:
        args += ["--out", out]
    return _run("fit_images_to_page.py", args)


@mcp.tool()
def prune_unused_media(doc: str, report: bool = True, keep: str = "",
                       out: str = "") -> dict:
    """剔除 docx 里"已删段但图片还在"的孤儿媒体，给文档瘦身（无损，图片质量不变）。

    **为什么需要**：python-docx 删段落**不删 media**。删掉 300 段（含 144 张证书图）后，
    word/media 里那 144 张图原封不动、relationships 也还在，文件从 97MB **涨到** 197MB，
    而 Word 里根本看不到。反复"搬入→删掉→再搬入"的循环里，每一轮的图都沉淀，
    最终体积 = 所有历史轮次之和。

    做法：扫所有 xml 收集被 r:embed/r:id/r:link 引用的 rId → 删掉 Type 为 /image
    且未被引用的 Relationship + 对应 media 文件 → 重打包。页眉页脚/超链接一律不碰。

    实测：197.2MB→127.2MB；99.6MB→87.2MB。

    keep="image12.jpg,image35.jpg" 可强制保留指定媒体。
    **跑完必须接 docx_integrity**（验 R3 图片缺失 / R1 悬空关系）。

    与 compress_docx_media 的分工：本工具无损删孤儿；瘦身后仍超限（如知识库 100MiB）
    再用 compress 重编码降质。顺序：先 prune，不够再 compress。

    report=True 默认只报告不写盘。
    """
    args = ["--doc", doc]
    if report:
        args.append("--report")
    if keep:
        args += ["--keep", keep]
    if out:
        args += ["--out", out]
    return _run("prune_unused_media.py", args)


@mcp.tool()
def page_backfill(docx: str, pdf: str = "auto", config: str = "",
                  mode: str = "fill", dry_run: bool = True) -> dict:
    """按 PDF 实测页码回填 docx 表格的"页码"列，并可复验是否漂移。

    **为什么单独做一个工具**：任何一次"加几项业绩/补几页资质/删一节"，前面所有材料的
    页码都会整体后移。手改数字的后果不是报错，而是**数字还在、只是错的**——评委按页码
    翻不到，证明材料视为未提供。本书 2026-12 一个项目改版 5 轮，页码回填手工做了 4 次。

    三条判据（都是实测踩出来的）：
      1. **页码取 PDF 页脚实测值，不要用"物理页序 − 前置页数"推算**
         —— 前置页数会变（本书目录从 2 页压到 1 页，硬编码 −2 立刻全体偏 1 页）。
         页脚印的 "— 15 —" 才是评委眼里的页码。
      2. **锚点必须跳过封面/目录/汇总表页**
         —— 目录里同样印着"营业执照"；清单表里把一堆材料名并列，命中即错。
         工具按"只在前置页之后 + 排除目录页 + 排除含表头特征词的页"三重过滤。
      3. **回填后必须复验**
         —— 填表本身可能改变分页（单元格变长→换行）。改完重新导 PDF 再跑 mode=verify。

    锚点匹配已内置表内文字与正文标题的三种不同形（实测必备）：
      "营业执照（副本复印件）" → 正文只写"营业执照"（末尾括注自动剥离）
      "土地估价机构备案函"     → 正文写"土地估价机构备案证明"（用 aliases 指路）
      "拟转让房地产评估项目（合同编号 2026-2-076）" → 正文标题挂"1、"序号
    同名多行（三条同名业绩仅编号不同）自动跳过已用页往后找。

    config JSON（示例见 references/page-number-backfill.md）：
      {
        "tables": [
          {"header_contains": "材料名称", "anchor_col": 1, "page_col": 4,
           "skip_anchor": "合计", "exclude": ["已提供"], "min_anchor_len": 3,
           "aliases": {"资产评估资格证书": "资产评估机构备案证明"},
           "anchor_extra": "{}（",     // 人名场景：把"李四"补成"李四（"再搜
           "start_after": "3. 执业资格证书",  // 只在该标题页之后找
           "pages": [] }               // 纯图片页无文字层时逐行给定物理页序
        ]
      }

    参数：
      docx   目标 docx（就地改；先备份）
      pdf    同版 PDF，auto=同目录同名 .pdf。**页码以这份为准，务必是刷新域后的最新导出**
      config 表格配置 JSON（文件路径或内联 JSON）
      mode   fill=回填 / verify=只比对不回写（改完重导 PDF 后跑）
      dry_run True=只看每行命中哪一页，不写盘（**第一次必跑**）

    exit_code: 0 全部命中 / 1 有未命中 / 2 verify 发现页码不一致（须重新回填）
    配套 references：page-number-backfill.md（判据与配置详解）、
    p2p-response-and-evidence-tables.md §四（PAGEREF 域路线，需页码可自动跳转时用那个）。
    """
    cfg = _resolve_json_file(config, "config")
    args = ["--docx", docx, "--config", cfg, "--mode", mode]
    if pdf:
        args += ["--pdf", pdf]
    if dry_run and mode != "verify":
        args.append("--dry-run")
    return _run("page_backfill.py", args)


if __name__ == "__main__":
    mcp.run()