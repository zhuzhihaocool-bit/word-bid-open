# -*- coding: utf-8 -*-
"""
build_envelope.py — 投标「密封封套 / 密封包封面」生成器（一页 A4，参数化）

为什么要脚本化：封套每个项目都要做，但字段极少（项目名/编号/包号/开标时间/份数），
手工改老板式必出四类事故：①忘改旧项目名②单行折行③溢出第二页④邮编地址抄错。
本脚本把这四类事故全部固化为机器检查。

用法（venv python）:
  # 1) 最常用：给一份 info.json
  python build_envelope.py --info info.json --out 密封封套.docx

  # 2) 命令行直填（字段少时）
  python build_envelope.py --name "2026年度土地评估服务项目" --no 某项目编号 \
      --packages "第1包至第6包（共6个包）" --open-time "2026年10月29日09时30分" \
      --content 1,4,2 --out 密封封套.docx

  # 3) 只演算不落盘（看排版档位与告警）
  python build_envelope.py --info info.json --dry-run

  # 4) 生成并验收（转 PDF 数页数 + 扫残留旧信息）
  python build_envelope.py --info info.json --out 密封封套.docx --check \
      --forbid "南开,2026JYZX-GK-021,评估机构备选库遴选项目"

info.json:
{
  "project": {
    "name": "2026年度土地评估服务项目",
    "no": "某项目编号",
    "packages": "第1包至第6包（共6个包）",
    "open_time": "2026年10月29日09时30分",
    "seal_text": "于{open_time}（指规定的开标日期及时间）开标之前不准启封"
  },
  "content": {"originals": 1, "copies": 4, "electronic": 2, "extra": []},
  "company": {"name": "...", "address": "...", "postcode": "...", "phone": "...",
              "authorized_rep": "...", "legal_rep": "..."}   # 缺省读 assets/company.json
}

设计要点:
  - 公司身份字段一律来自 assets/company.json（单一数据源），info.json 只做项目级覆盖
  - 自动排版：按「能放下的最大行距」择优；单行超宽自动降字号（15→11pt），不静默折行
  - 一页断言：--check 转 PDF 数页数，≠1 页即 FAIL（封套必须单页）
  - 版面复刻自实绩版：A4/边距1.27cm/标题黑体36pt/信息栏宋体15pt加粗/左缩进2.1cm/
    顶底横线用下划线空格/密封条用•点线
退出码: 0=成功（含 --check 全过）；2=失败
"""
import os, sys, re, json, argparse, zipfile

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

from docx import Document
from docx.shared import Pt, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(os.path.dirname(HERE), "assets")
DEFAULT_COMPANY = os.path.join(ASSETS, "company.json")

# ---------- 版面常量（取自实绩版实测） ----------
PAGE_W_TW, PAGE_H_TW = 11900, 16840          # A4 竖版 twips
MARGIN_TW = 720                              # 四边 1.27cm
FONT_CN, FONT_TITLE = "宋体", "黑体"
SZ_TITLE, SZ_INFO, SZ_SEAL, SZ_BOX = 36, 15, 16, 11
IND_LEFT_TW = 1200                           # 信息栏左缩进 2.1cm
BOX_W_TW = 7800                              # 内含方框宽 13.76cm
LINE_MULTIPLIERS = [3.0, 2.75, 2.5, 2.25, 2.0, 1.85, 1.7, 1.6, 1.5, 1.4, 1.32, 1.25, 1.2]
INFO_SIZES = [15, 14, 13, 12, 11]
SEAL_SIZES = [15, 14, 13, 12, 11]

CONTENT_W_PT = (PAGE_W_TW - 2 * MARGIN_TW) / 20.0     # 版心宽 pt（1pt = 20twips）
CONTENT_H_PT = (PAGE_H_TW - 2 * MARGIN_TW) / 20.0
INFO_W_PT = CONTENT_W_PT - IND_LEFT_TW / 20.0

DEFAULTS = {
    "project": {"name": "", "no": "", "packages": "", "open_time": "",
                "seal_text": "于{open_time}（指规定的开标日期及时间）开标之前不准启封"},
    "content": {"originals": 1, "copies": 4, "electronic": 2, "extra": [],
                # copy_mark: none=不印 / checkbox=□正本□副本（默认，交用户手勾）
                #            正本 / 副本 = 印固定字样（分装两册分别打时用）
                "copy_mark": "none"},
}


# ---------------- 正副本标识 ----------------
def copy_mark_text(content):
    """返回要印的标识文字，None 表示不印。

    分装场景（正本、副本分别密封）招标文件普遍要求"注明正本、副本字样"。
    推荐印 **勾选框**：一版文件打两份，一份勾正本一份勾副本，不会打错。
    印固定字样只适合"两册分别用不同文件打印"的场景。
    """
    m = str(content.get("copy_mark") or "none").strip()
    if m in ("", "none", "no", "false", "0"):
        return None
    if m.lower() in ("checkbox", "box", "勾选", "yes", "true", "1"):
        return "□ 正本　　　□ 副本"
    # 固定字样
    return "（%s）" % m


# ---------------- 文本度量 ----------------
def text_width(s, size):
    """近似字宽：全角=字号，半角≈0.52字号。判断折行时宁保守不乐观。"""
    return sum(size if ord(c) > 127 else size * 0.52 for c in s)


def line_h(size, mult=1.0):
    """Word 单倍行高约 1.18×字号（宋体实测偏 1.17~1.19，取上界宁保守）。"""
    return size * 1.18 * mult


def fit_size(text, max_w, sizes, bold=False):
    """返回 (能单行放下的最大字号, 是否放下)。"""
    for s in sizes:
        if text_width(text, s) * (1.06 if bold else 1.0) <= max_w:
            return s, True
    return sizes[-1], False


def choose_size(text, max_w, sizes, bold=False, max_lines=1):
    """优先保字号、允许折行到 max_lines；只有折行数超限才降字号。

    地址这类长字段宁可折两行也要保住 15pt（折行是正常排版，缩到 11pt 会明显小一号）。
    返回 (字号, 行数)。
    """
    factor = 1.06 if bold else 1.0
    for s in sizes:
        lines = int((text_width(text, s) * factor + max_w - 0.01) // max_w) or 1
        if lines <= max_lines:
            return s, lines
    s = sizes[-1]
    lines = int((text_width(text, s) * factor + max_w - 0.01) // max_w) or 1
    return s, lines


def estimate_height(info_rows, spacing, box_lines, seal_sz, seal_lines):
    """估算总高 pt：固定块 + 信息栏可变块。info_rows: (txt, size, lines)。"""
    h = line_h(SZ_INFO) + line_h(SZ_SEAL)          # 顶横线 + 上密封条
    h += 8 + line_h(SZ_TITLE) + 10                 # 标题及其前后距
    for _txt, sz, lines in info_rows:              # 信息栏（按实际行数）
        h += line_h(sz, spacing) * lines
    h += 12 + box_lines * line_h(SZ_BOX) + 12 + 22  # 方框（含 cellMar 与前后距）
    h += line_h(seal_sz) * seal_lines              # 启封说明
    h += line_h(SZ_SEAL) + 10 + line_h(SZ_INFO)    # 下密封条 + 底横线
    return h


# ---------------- OOXML 工具 ----------------
def zero_indent(p):
    """清首行缩进：正文样式常带 firstLineChars=2，只设 firstLine 无效。"""
    pf = p.paragraph_format
    pf.first_line_indent = Pt(0)
    ind = p._p.get_or_add_pPr().find(qn("w:ind"))
    if ind is not None and ind.get(qn("w:firstLineChars")) is not None:
        ind.set(qn("w:firstLineChars"), "0")


def cn_font(run, name, size, bold=False, underline=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.underline = underline
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for a in ("w:ascii", "w:eastAsia", "w:hAnsi", "w:cs"):
        rFonts.set(qn(a), name)


def new_par(doc, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0, spacing=1.0,
            left_pt=None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = spacing
    if left_pt:
        pf.left_indent = Pt(left_pt)
    zero_indent(p)
    return p


def rule_line(doc, before=0):
    """顶/底横线：段落下边框。

    坑：老版用「空格 + 下划线」模拟，Word 会裁掉行尾空格、下划线不渲染，
    导出 PDF 后横线整个消失。段落下边框才是稳的。
    pBdr 在 pPr 里必须排在 spacing/ind/jc 之前，故用 insert_element_before 定位。
    """
    p = new_par(doc, before=before, after=0)
    cn_font(p.add_run(" "), FONT_CN, SZ_INFO)   # 用 15pt 空格撑出线高
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    pBdr.append(bottom)
    pPr.insert_element_before(
        pBdr, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
        "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
        "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
        "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
        "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
        "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")
    return p


def seal_line(doc):
    """密封条点线：打印后裁下贴封口。"""
    p = new_par(doc, WD_ALIGN_PARAGRAPH.CENTER)
    cn_font(p.add_run("•" + " " * 7 + "密" + " " * 7 + "封" + " " * 7 + "条" + " " * 7 + "•"),
            FONT_CN, SZ_SEAL)
    return p


def content_box(doc, lines):
    """「内含」明细方框：单列多行、仅外框、固定布局。"""
    tbl = doc.add_table(rows=len(lines), cols=1)
    tblPr = tbl._tbl.tblPr
    for tag in ("w:tblW", "w:jc", "w:tblLayout", "w:tblBorders", "w:tblCellMar"):
        for e in tblPr.findall(qn(tag)):
            tblPr.remove(e)
    # 必须按 schema 顺序：tblW → jc → tblLayout → tblCellMar → tblBorders
    e = OxmlElement("w:tblW"); e.set(qn("w:w"), str(BOX_W_TW)); e.set(qn("w:type"), "dxa"); tblPr.append(e)
    e = OxmlElement("w:jc"); e.set(qn("w:val"), "center"); tblPr.append(e)
    e = OxmlElement("w:tblLayout"); e.set(qn("w:type"), "fixed"); tblPr.append(e)
    mar = OxmlElement("w:tblCellMar")
    for side, w in (("top", 80), ("left", 200), ("bottom", 80), ("right", 140)):
        m = OxmlElement("w:" + side); m.set(qn("w:w"), str(w)); m.set(qn("w:type"), "dxa"); mar.append(m)
    tblPr.append(mar)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right"):
        b = OxmlElement("w:" + edge)
        b.set(qn("w:val"), "single"); b.set(qn("w:sz"), "8")
        b.set(qn("w:space"), "0"); b.set(qn("w:color"), "000000")
        borders.append(b)
    for edge in ("insideH", "insideV"):
        b = OxmlElement("w:" + edge)
        b.set(qn("w:val"), "none"); b.set(qn("w:sz"), "0")
        b.set(qn("w:space"), "0"); b.set(qn("w:color"), "auto")
        borders.append(b)
    tblPr.append(borders)

    for row, txt in zip(tbl.rows, lines):
        p = row.cells[0].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf = p.paragraph_format
        pf.space_before = Pt(1); pf.space_after = Pt(1); pf.line_spacing = 1.0
        zero_indent(p)
        cn_font(p.add_run(txt), FONT_CN, SZ_BOX)
    return tbl


# ---------------- 数据装配 ----------------
def load_json(path):
    with open(path, encoding="utf-8-sig") as f:
        return json.load(f)


def load_company(path):
    """读公司信息：保留全部非下划线字段（含嵌套 dict），返回 (usable, notes)。"""
    if not path or not os.path.isfile(path):
        return {}, []
    raw = load_json(path)
    usable = {k: v for k, v in raw.items() if not k.startswith("_")}
    notes = []
    for k, v in raw.items():
        if k.startswith("_") and k.endswith("_pending_verify"):
            notes.append("%s: %s" % (k.strip("_").replace("_pending_verify", ""), v))
    return usable, notes


def info_rows_of(project, company):
    """信息栏行序，对齐招标文件「密封和标记」条款：项目名→编号→包号→投标人七要素。"""
    rows = [("项目名称：", project["name"]), ("项目编号：", project["no"])]
    if project.get("packages"):
        rows.append(("所投包号：", project["packages"]))
    rows += [
        ("投标人名称（盖章）：", company.get("name", "")),
        ("投标人地址：", company.get("address", "")),
        ("邮编：", company.get("postcode", "")),
        ("联系电话：", company.get("phone", "")),
        ("授权代表：", company.get("authorized_rep") or company.get("default_authorized_rep", "")),
        ("法定代表人：", company.get("legal_rep", "")),
    ]
    return rows


def content_lines(content):
    lines = ["内含：",
             "纸质投标文件正本 %d 份；" % int(content.get("originals", 1)),
             "纸质投标文件副本 %d 份；" % int(content.get("copies", 4))]
    if int(content.get("electronic", 0)):
        lines.append("电子版投标文件 %d 份。" % int(content.get("electronic")))
    for x in content.get("extra") or []:
        x = str(x)
        lines.append(x if x.endswith(("。", "；")) else x + "；")
    return lines


# ---------------- 版面预演（估算与构建共用，避免两套逻辑漂移） ----------------
def layout(project, content, company, spacing):
    """返回 (seal_text, info_rows, seal_sz, seal_lines, box, warn)。info_rows: (txt, size, lines)"""
    seal_text = project["seal_text"].format(open_time=project["open_time"])
    info_rows, warn = [], []
    for label, value in info_rows_of(project, company):
        txt = label + (value or "")
        # 超过 34 字的长字段（地址/包号枚举）允许折两行，保住字号
        max_lines = 2 if len(txt) > 34 else 1
        sz, lines = choose_size(txt, INFO_W_PT, INFO_SIZES, bold=True, max_lines=max_lines)
        if lines > max_lines:
            warn.append("信息栏超宽且 11pt 下仍折行: %s" % txt)
        info_rows.append((txt, sz, lines))
    seal_sz, seal_lines = choose_size(seal_text, CONTENT_W_PT, SEAL_SIZES, bold=True, max_lines=1)
    if seal_lines > 1:
        warn.append("启封说明 11pt 下仍超宽将折行，建议核对招标文件原文措辞")
    return seal_text, info_rows, seal_sz, seal_lines, content_lines(content), warn


# ---------------- 构建 ----------------
def build_doc(project, seal_text, info_rows, seal_sz, box, spacing, out, copy_mark=None):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Twips(PAGE_W_TW), Twips(PAGE_H_TW)
    sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Twips(MARGIN_TW)
    sec.header_distance, sec.footer_distance = Twips(851), Twips(992)

    for p in list(doc.paragraphs):          # 清掉默认空段
        doc.element.body.remove(p._p)

    rule_line(doc)                          # 顶横线
    seal_line(doc)                          # 上密封条

    t = new_par(doc, WD_ALIGN_PARAGRAPH.CENTER, before=8, after=10)
    cn_font(t.add_run("投 标 文 件"), FONT_TITLE, SZ_TITLE)

    for txt, sz, _lines in info_rows:
        i = txt.index("：") + 1 if "：" in txt else len(txt)
        p = new_par(doc, before=0, after=0, spacing=spacing, left_pt=IND_LEFT_TW / 20.0)
        cn_font(p.add_run(txt[:i]), FONT_CN, sz, bold=True)
        if txt[i:]:
            cn_font(p.add_run(txt[i:]), FONT_CN, sz, bold=True)

    content_box(doc, box)

    if copy_mark:
        # 正副本标识：18pt 加粗居中，在启封说明之上，醒目但不抢标题
        cm = new_par(doc, WD_ALIGN_PARAGRAPH.CENTER, before=10, after=10)
        cm.paragraph_format.line_spacing = 1.0      # 不随正文行距缩放
        cn_font(cm.add_run(copy_mark), FONT_CN, 20, bold=True)

    sp = new_par(doc, WD_ALIGN_PARAGRAPH.CENTER, before=14, after=18)
    cn_font(sp.add_run(seal_text), FONT_CN, seal_sz, bold=True)

    seal_line(doc)                          # 下密封条
    rule_line(doc, before=10)               # 底横线

    out_abs = os.path.abspath(out)
    os.makedirs(os.path.dirname(out_abs) or ".", exist_ok=True)
    doc.save(out_abs)
    return out_abs


def measure_pages(path):
    """转 PDF 数页数。返回 (pages 或 None, err)。"""
    import tempfile, time
    pdf = os.path.join(tempfile.gettempdir(), "_envpage_%d.pdf" % os.getpid())
    try:
        if os.path.exists(pdf):
            os.remove(pdf)
        import win32com.client as win32
        import pymupdf
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        d = app.Documents.Open(os.path.abspath(path), ReadOnly=True, AddToRecentFiles=False)
        d.ExportAsFixedFormat(pdf, 17)
        d.Close(False)
        app.Quit()
        time.sleep(0.4)
        pages = len(pymupdf.open(pdf))
        os.remove(pdf)
        return pages, None
    except Exception as e:
        try:
            if os.path.exists(pdf):
                os.remove(pdf)
        except Exception:
            pass
        return None, repr(e)


# ---------------- 生成 ----------------
def generate(info, company, out, dry_run=False, company_notes=None, max_tries=None):
    """max_tries=None 时按是否带正副本标识自动定：带标识要素多、占高，需多试几档。"""
    if max_tries is None:
        max_tries = 6 if copy_mark_text(info.get("content") or {}) else 3
    project = dict(DEFAULTS["project"])
    project.update({k: v for k, v in (info.get("project") or {}).items() if v})
    content = dict(DEFAULTS["content"])
    content.update(info.get("content") or {})

    missing = [k for k in ("name", "no", "open_time") if not project.get(k)]
    if missing:
        print("[FAIL] 缺必填字段: %s（封套缺项目名/编号/开标时间属废标风险）" % ", ".join(missing))
        return 2

    # 先用估算筛选候选行距（估算偏保守，只为少跑几轮 COM）
    probe = layout(project, content, company, LINE_MULTIPLIERS[0])
    seal_text0, info_rows0, seal_sz0, seal_lines0, box0, warn = probe
    ests = [(m, estimate_height(info_rows0, m, len(box0), seal_sz0, seal_lines0))
            for m in LINE_MULTIPLIERS]
    feasible = [(m, h) for m, h in ests if h <= CONTENT_H_PT * 1.0]
    if not feasible:
        feasible = [ests[-1]]
        warn.append("压到最小行距估算仍超版心（%.1fpt），需人工处理" % ests[-1][1])

    chosen_m, chosen_est = feasible[0]
    _, info_rows, seal_sz, seal_lines, box, warn2 = layout(project, content, company, chosen_m)
    waste = [w for w in warn + warn2 if w not in warn] or warn

    plan = {"info_rows": len(info_rows), "line_spacing": chosen_m,
            "info_sizes": [r[1] for r in info_rows],
            "info_line_counts": [r[2] for r in info_rows],
            "seal_size": seal_sz, "seal_lines": seal_lines, "box_rows": len(box),
            "est_height_pt": round(chosen_est, 1), "content_height_pt": round(CONTENT_H_PT, 1),
            "pages": None, "tries": 0, "warnings": warn2}
    print("PLAN " + json.dumps(plan, ensure_ascii=False))
    for w in warn2:
        print("[WARN] " + w)
    for n in (company_notes or []):
        print("[WARN] 公司信息待核验 → " + n)

    if dry_run:
        print("[DRY-RUN] 未落盘；上述为估算档位，实跑会自动实测页数并按需降档。")
        return 0

    # 闭环：从估算档位起逐档下调，实测页数为 1 即停
    for attempt, (m, _h) in enumerate(feasible[:max_tries], 1):
        _, info_rows, seal_sz, seal_lines, box, _w = layout(project, content, company, m)
        out_abs = build_doc(project, seal_text0, info_rows, seal_sz, box, m, out,
                            copy_mark=copy_mark_text(content))
        pages, err = measure_pages(out_abs)
        plan.update({"line_spacing": m, "pages": pages, "tries": attempt})
        print("[TRY %d] 行距 %.2f → 页数 %s" % (attempt, m, pages if pages else "未测(%s)" % err))
        if pages == 1:
            print("[PASS] 已生成: %s（行距 %.2f，单页）" % (out_abs, m))
            info["_rendered"] = {"project": project, "seal_text": seal_text0,
                                 "box": box, "plan": plan, "pages": 1}
            return 0
        if pages is None:            # COM 不可用，信任估算，落盘并告警
            print("[WARN] 无法实测页数（%s），已按估算档位落盘，请人工目检页数" % err)
            info["_rendered"] = {"project": project, "seal_text": seal_text0,
                                 "box": box, "plan": plan, "pages": None}
            return 0

    print("[FAIL] 已试 %d 档行距仍非单页，需人工缩内容或换更小的字号方案" % min(max_tries, len(feasible)))
    return 2


# ---------------- 验收 ----------------
def check(out, forbid=None, expect=None, known_pages=None):
    """一页断言 + 残留扫描 + 必填核对。返回 (rc, report)。"""
    rep = {"pages": known_pages, "hits": [], "miss": [], "ok": True}
    path = os.path.abspath(out)

    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", "ignore")
    plain = "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", xml, re.S))
    # 页眉页脚也要扫，防旧项目信息藏在页眉
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if re.match(r"word/(header|footer)\d*\.xml$", n):
                plain += "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>",
                                            z.read(n).decode("utf-8", "ignore"), re.S))

    rep["hits"] = [k for k in (forbid or []) if k and k in plain]
    rep["miss"] = [k for k in (expect or []) if k and k not in plain]
    if rep["hits"] or rep["miss"]:
        rep["ok"] = False

    if rep["pages"] is None:
        rep["pages"], err = measure_pages(path)
        if err:
            rep["pages"] = "未测（%s）" % err
    if rep["pages"] != 1 and not str(rep["pages"]).startswith("未测"):
        rep["ok"] = False

    print("REPORT_JSON " + json.dumps(rep, ensure_ascii=False))
    if rep["hits"]:
        print("[FAIL] 残留旧信息: %s" % " / ".join(rep["hits"]))
    if rep["miss"]:
        print("[FAIL] 缺少应有文本: %s" % " / ".join(rep["miss"]))
    if rep["pages"] != 1 and not str(rep["pages"]).startswith("未测"):
        print("[FAIL] 页数=%s，封套必须单页" % rep["pages"])
    if rep["pages"] != 1 and str(rep["pages"]).startswith("未测"):
        print("[WARN] %s，请人工目检页数" % rep["pages"])
    return (0 if rep["ok"] else 2), rep


# ---------------- CLI ----------------
def main():
    ap = argparse.ArgumentParser(description="投标密封封套生成器（一页 A4）")
    ap.add_argument("--info", help="info.json（project/content/company）")
    ap.add_argument("--company", default=DEFAULT_COMPANY, help="公司信息 json，默认 assets/company.json")
    ap.add_argument("--name", help="项目名称")
    ap.add_argument("--no", dest="no", help="项目编号")
    ap.add_argument("--packages", help="所投包号，如 第1包至第6包（共6个包）")
    ap.add_argument("--open-time", dest="open_time", help="开标时间，如 2026年10月29日09时30分")
    ap.add_argument("--seal-text", dest="seal_text", help="启封说明模板，{open_time} 会被替换")
    ap.add_argument("--content", help="正本,副本,电子版 份数，如 1,4,2")
    ap.add_argument("--out", help="输出 docx 路径")
    ap.add_argument("--copy-mark", dest="copy_mark",
                    choices=["none", "checkbox", "正本", "副本"],
                    help="正副本标识：checkbox=□正本□副本（分装推荐，交用户手勾）；"
                         "正本/副本=印固定字样（两册分文件打印时用）；none=不印")
    ap.add_argument("--dry-run", action="store_true", help="只演算排版档位，不落盘")
    ap.add_argument("--check", action="store_true", help="生成后验收（页数/残留/必填）")
    ap.add_argument("--forbid", default="", help="逗号分隔的残留词（旧项目名/旧编号）")
    a = ap.parse_args()

    info = load_json(a.info) if a.info else {}
    info.setdefault("project", {})
    info.setdefault("content", {})

    for k in ("name", "no", "packages", "open_time", "seal_text"):
        v = getattr(a, k, None)
        if v:
            info["project"][k] = v
    if a.content:
        parts = [int(x) for x in re.split(r"[,，]", a.content) if x.strip()]
        info["content"].update(dict(zip(("originals", "copies", "electronic"), parts)))
    if getattr(a, "copy_mark", None):
        info["content"]["copy_mark"] = a.copy_mark

    if not a.out and not a.dry_run:
        print("[FAIL] 需要 --out（或改用 --dry-run 仅演算）")
        return 2

    company, notes = load_company(a.company)
    company.update({k: v for k, v in (info.get("company") or {}).items() if v})

    rc = generate(info, company, a.out or "", dry_run=a.dry_run, company_notes=notes)
    if rc or a.dry_run:
        return rc

    if a.check:
        proj = info.get("_rendered", {}).get("project", {})
        expect = [x for x in (proj.get("name"), proj.get("no"), proj.get("open_time")) if x]
        forbid = [x.strip() for x in a.forbid.split(",") if x.strip()]
        return check(a.out, forbid=forbid, expect=expect,
                     known_pages=info.get("_rendered", {}).get("pages"))[0]
    return 0


if __name__ == "__main__":
    sys.exit(main())
