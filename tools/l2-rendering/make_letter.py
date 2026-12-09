# -*- coding: utf-8 -*-
"""
make_letter.py — 往来函 / 报送函 改写生成器（以历史函件为版式底版，保留页眉与红章）

为什么要脚本化：往来函每个项目都要发一份，本质是"换抬头 + 换事由 + 换要求"，但手工改
必出六类事故（2026-11-10 某集团单位、2026-11-13 某国企单位两次实测）：
  ① 红章浮动图被改小/被删（用户明令：不许改印章图片尺寸）
  ② 正文变长 → 落款被挤到第 2 页，或红章溢出页底被裁
  ③ 删段落导致 doc.paragraphs 索引位移，改落款时报 IndexError
  ④ 旧项目名/旧事项词（如线上标残留"密封/邮寄"）漏删
  ⑤ **锚点段文字残留**：浮动章的 anchor 段落本身带着旧函的某条正文（如"扫描回传：…"），
     脚本只删"标题→锚点"之间，锚点段文字会原样留在新函里（某国企单位撞过一次）
  ⑥ **锚点后的旧落款杂物残留**：模板落款区可能还有"联系方式：…邮箱…"之类段落，
     不属于 unit/date/contact 三段，会跟着新函一起发出去
本脚本把六类固化为默认行为 + 机器校验。

另一个必治的病：**红章位置是按段落锚定的**（positionV relativeFrom=paragraph），正文长度
一变，章就整体上移/下移——内容变长时章顶出页底，变短时章盖住正文。脚本因此内置
`seal.auto_fit`：导出 PDF 实测落款 y 与章 bbox，迭代调 v_offset 让"章顶 ≈ 落款顶 - seal_above"，
并断言章在页内、章顶与正文最后一行留出 gap。

用法（venv python）:
  python make_letter.py --spec letter.json --out 往来函（XX 事项）.docx
  python make_letter.py --spec letter.json --dry-run        # 只演算，不落盘
  python make_letter.py --spec letter.json --out X.docx --check                 # 生成 + 校准章位 + 全套校验
  python make_letter.py --spec letter.json --out X.docx --check --no-fit-seal   # 只校验，不自动移章

letter.json（★ 为 2026-11-13 新增键）:
{
  "template": "D:/OneDrive/…/往来函（某化工集团 打印、盖章以及扫描上传）.docx",
  "title": "往来函",                       # 可省，默认沿用模板首段
  "to": "总公司研究发展中心：",             # 抬头（顶格）
  "intro": ["现天津分公司正参加……，现将……报告如下，请予协助："],
  "sections": [
    {"title": "一、盖章要求", "items": ["1.……", "2.……"]},
    {"title": "四、手持件", "items": ["1.……"], "page_break": true}   # ★ 该节强制另起一页
  ],
  "closing": ["以上事项请于今日办妥，以免影响报送时限。"],
  "sign_unit": "某某资产评估土地房地产估价有限公司（示例分公司）",
  "sign_contact": "",                      # 留空 = 删除落款联系人行（章大时避免遮电话）
  "date": "二〇二六年十一月十日",
  "unit_space_before": 60,                 # ★ 落款段前留白(pt)，给红章腾出上方空间
  "layout": {"font": "宋体", "size": 12, "line_spacing": 1.15, "head_space_before": 6},
  "seal": {"keep": true, "v_offset": 0,    # 尺寸恒不改（铁律）；v_offset 只是起点，auto_fit 会再校准
           "auto_fit": true, "seal_above": 105},   # ★ 章顶 = 落款顶 - seal_above(pt)
  "clean": {"anchor": true, "stray_drop": ["@", "邮箱"]},   # ★ 锚点段清字 / 锚点后杂物清理关键词
  "checks": {"must": ["总公司研究发展中心"], "forbid": ["旧项目名", "旧项目简称", "旧项目编号"]}
}

设计要点（踩过的坑 → 机制）:
  - **红章尺寸恒不改**：只允许调 positionV/H；resize 参数故意不提供。要缩小印章请改模板。
  - **锚点段文字先清空**：只保留含 w:drawing 的那个 run，其余 run 整颗删掉（不是清文字，
    避免残留空 run 撑行高）。锚点段本身绝不删——删段=章一起丢。
  - 段落删除**放到最后**统一执行，避免 doc.paragraphs 索引漂移。
  - 落款区空段自动清理（章节间空行用 head_space_before 代替），一页控制优先于空行美观。
  - **--check 的 PDF 导出双引擎兜底**：本机 gencache 的 gen_py 缓存曾损坏
    （"module 'win32com.gen_py.…' has no attribute 'CLSIDToClassMap'"），check 直接崩。
    现在先动态 Dispatch + SaveAs(FileFormat=17)，失败再退 gencache。
退出码: 0=成功；2=失败（越界/多页/章压正文/残留词/缺必填词/章尺寸被改）
"""
import os, sys, re, json, argparse

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

WPURL = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP = "{%s}" % WPURL
EMU_PER_PT = 12700
DATE_RE = re.compile(r"(二[〇○零]|20\d{2})[^，。；]{0,14}日")
UNIT_KEY = "某某评估"  # 示例：本公司函件标题中的单位简称，按需修改
# 锚点段落之后的旧落款杂物（邮箱 / 联系方式行）默认清理关键词
DEFAULT_STRAY_DROP = ["@", "邮箱"]


# ---------------------------------------------------------------- spec
def load_spec(arg: str) -> dict:
    arg = (arg or "").strip()
    if arg.startswith("{"):
        return json.loads(arg)
    with open(arg, encoding="utf-8-sig") as f:
        return json.load(f)


# ---------------------------------------------------------------- 定位
def locate(doc):
    """返回模板中各关键段落对象：标题 / 红章锚点 / 落款单位 / 日期 / 联系人"""
    ps = list(doc.paragraphs)
    out = {"title": None, "seal": None, "unit": None, "date": None, "contact": None}

    for p in ps:
        if p.text.strip().replace(" ", "") == "往来函":
            out["title"] = p
            break
    if out["title"] is None and ps:
        out["title"] = ps[0]

    for p in ps:
        if p._element.findall(".//" + qn("w:drawing")):
            out["seal"] = p
            break

    for p in reversed(ps):
        t = p.text.strip()
        if len(t) > 8 and UNIT_KEY in t and "联系电话" not in t:
            out["unit"] = p
            break
    for p in reversed(ps):
        if DATE_RE.search(p.text.strip()):
            out["date"] = p
            break
    for p in reversed(ps):
        if "联系电话" in p.text:
            out["contact"] = p
            break
    return out


def set_para_text(par, text):
    """保留首个 run 的格式写入新文字（不新建 run，避免格式丢失）"""
    runs = par.runs
    if not runs:
        par.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""


def drop(par):
    el = par._element
    el.getparent().remove(el)


def seal_extent(docx_path: str):
    """读红章图片尺寸 (cx, cy) EMU —— 用于"尺寸未变"的真实比对，而不是嘴上说没改"""
    try:
        d = docx.Document(docx_path)
    except Exception:
        return None
    for p in d.paragraphs:
        a = p._element.findall(".//" + WP + "anchor")
        if a:
            e = a[0].find(WP + "extent")
            if e is not None:
                return (int(e.get("cx")), int(e.get("cy")))
    return None


def get_voffset(doc):
    for p in doc.paragraphs:
        a = p._element.findall(".//" + WP + "anchor")
        if a:
            v = a[0].find(".//" + WP + "positionV/" + WP + "posOffset")
            if v is not None:
                return int(v.text)
    return None


def set_voffset(doc, val: int):
    for p in doc.paragraphs:
        a = p._element.findall(".//" + WP + "anchor")
        if a:
            v = a[0].find(".//" + WP + "positionV/" + WP + "posOffset")
            if v is not None:
                v.text = str(int(val))
                return True
    return False


# ---------------------------------------------------------------- 模板净化
def sanitize(doc, pos, spec):
    """清空红章锚点段文字 + 清掉锚点之后的旧落款杂物。

    ⑤ 锚点段文字残留：anchor 段落里除含 drawing 的 run 外全部删除（连 run 一起删）。
    ⑥ 锚点后杂物：unit/date/contact 三段受保护，其余有文字的段落按 clean.stray_drop
       关键词判定——命中即删，未命中只报告（不擅自删用户可能想要的段落）。
    """
    rep = {"anchor_text_cleared": False, "stray_found": [], "stray_dropped": []}
    anchor = pos["seal"]
    clean = spec.get("clean", {}) or {}

    if clean.get("anchor", True) is not False:
        keep = None
        for r in anchor.runs:
            if r._element.findall(".//" + qn("w:drawing")):
                keep = r._element
                break
        if keep is not None:
            if anchor.text.strip():
                rep["anchor_text_cleared"] = True
            for r in list(anchor.runs):
                if r._element is keep:
                    continue
                r._element.getparent().remove(r._element)

    kws = clean.get("stray_drop", DEFAULT_STRAY_DROP)
    protect = set()
    for k in ("unit", "date", "contact"):
        if pos.get(k) is not None:
            protect.add(id(pos[k]._element))
    anchor_el = anchor._element
    started = False
    for el in list(doc.element.body):
        if el is anchor_el:
            started = True
            continue
        if not started or not el.tag.endswith("}p"):
            continue
        if id(el) in protect:
            continue
        txt = "".join(t.text or "" for t in el.findall(".//" + qn("w:t"))).strip()
        if not txt:
            continue
        if kws and any(k in txt for k in kws):
            el.getparent().remove(el)
            rep["stray_dropped"].append(txt[:40])
        else:
            rep["stray_found"].append(txt[:40])
    return rep


# ---------------------------------------------------------------- 生成
def build(spec: dict, dry_run: bool = False) -> dict:
    tpl = spec["template"]
    out = spec.get("out")
    if not os.path.isfile(tpl):
        raise SystemExit("模板不存在：%s" % tpl)

    doc = docx.Document(tpl)
    pos = locate(doc)
    if pos["seal"] is None:
        raise SystemExit("模板里没找到红章浮动图（w:drawing）。换一份带章的底版，或把 seal.keep 设 false 后手工处理。")
    if pos["unit"] is None or pos["date"] is None:
        raise SystemExit("模板里没定位到落款单位/日期段，请检查模板是否为标准往来函。")

    lay = spec.get("layout", {})
    font = lay.get("font", "宋体")
    size = Pt(lay.get("size", 12))
    spacing = lay.get("line_spacing", 1.15)
    head_before = Pt(lay.get("head_space_before", 6))

    clean_rep = sanitize(doc, pos, spec)

    # 1) 落款与日期文字（先改，避免后面删段造成索引漂移）
    set_para_text(pos["unit"], spec.get("sign_unit", pos["unit"].text.strip()))
    set_para_text(pos["date"], spec.get("date", pos["date"].text.strip()))

    # 2) 联系人行：留空则删除
    contact = spec.get("sign_contact", None)
    if pos["contact"] is not None:
        if contact:
            set_para_text(pos["contact"], contact)
        else:
            drop(pos["contact"])

    # 2b) 落款段前留白（给红章腾上方空间；章位 auto_fit 以落款顶为基准）
    if spec.get("unit_space_before"):
        pos["unit"].paragraph_format.space_before = Pt(spec["unit_space_before"])

    # 3) 删除标题后、红章锚点前的一切旧正文（红章段必须保留）
    anchor_el = pos["seal"]._element
    title_el = pos["title"]._element
    body_el = doc.element.body
    started = False
    for child in list(body_el):
        if child is title_el:
            started = True
            continue
        if not started:
            continue
        if child is anchor_el:
            break
        if child.tag.endswith("}p"):
            body_el.remove(child)

    # 4) 在红章锚点前重建正文
    def mk(kind, text, page_break=False):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = spacing
        pf.space_before = head_before if kind == "head" else Pt(0)
        pf.space_after = Pt(0)
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if kind in ("body", "head"):
            pf.first_line_indent = size * 2
        if page_break:
            pf.page_break_before = True
        if text:
            r = p.add_run(text)
            r.font.name = font
            r.font.size = size
            r._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font)
            if kind == "head":
                r.font.bold = True
                # 节标题与下一条同页，避免页末孤标题（2026-12 和平区项目实测：
                # "三、邮寄"落在第 1 页末、正文翻到第 2 页，只能事后手补 keep_with_next）
                pf.keep_with_next = True
                pf.keep_together = True
        return p

    def emit(kind, text, page_break=False):
        p = mk(kind, text, page_break)
        anchor_el.addprevious(p._element)

    emit("blank", "")
    if spec.get("to"):
        emit("body0", spec["to"])
    for t in spec.get("intro", []):
        emit("body", t)
    for sec in spec.get("sections", []):
        emit("head", sec["title"], bool(sec.get("page_break")))
        for it in sec.get("items", []):
            emit("body", it)
    for t in spec.get("closing", []):
        emit("body", t)
    emit("blank", "")

    # 5) 落款区空段清理（章与单位名之间、单位名与日期之间），一页优先
    ps = list(doc.paragraphs)
    iu = next((i for i, x in enumerate(ps) if x.text.strip().startswith(UNIT_KEY) and i > 5), None)
    idate = next((i for i, x in enumerate(ps) if DATE_RE.search(x.text.strip())), None)
    if iu is not None and idate is not None and idate > iu:
        for j in range(idate - 1, iu, -1):
            p = ps[j]
            if not p.text.strip() and not p._element.findall(".//" + qn("w:drawing")):
                drop(p)
        if iu - 1 >= 0:
            p = ps[iu - 1]
            if not p.text.strip() and not p._element.findall(".//" + qn("w:drawing")):
                drop(p)

    # 6) 红章：只调位置，尺寸恒不改
    seal = spec.get("seal", {}) or {}
    if seal.get("keep", True) is False:
        drop(pos["seal"])
    elif seal.get("v_offset") is not None:
        set_voffset(doc, int(seal["v_offset"]))

    rep = {
        "template": tpl,
        "out": out,
        "sections": len(spec.get("sections", [])),
        "items": sum(len(s.get("items", [])) for s in spec.get("sections", [])),
        "seal_kept": seal.get("keep", True) is not False,
        "seal_size_unchanged": True,
        "clean": clean_rep,
        "dry_run": dry_run,
        "warnings": [],
    }
    if clean_rep["stray_found"]:
        rep["warnings"].append("锚点后有可疑残留段（未删，请人工确认）：%s" % clean_rep["stray_found"])
    if dry_run:
        rep["paragraphs_preview"] = [p.text for p in doc.paragraphs if p.text.strip()]
        return rep

    if not out:
        raise SystemExit("缺少 --out（或 spec.out）")
    os.makedirs(os.path.dirname(os.path.abspath(out)) or ".", exist_ok=True)
    doc.save(out)
    rep["saved"] = out
    # 真实比对章尺寸（不是自证清白）
    t_ext, o_ext = seal_extent(tpl), seal_extent(out)
    rep["seal_size_unchanged"] = (t_ext is not None and t_ext == o_ext)
    rep["seal_extent"] = {"template": t_ext, "out": o_ext}
    return rep


# ---------------------------------------------------------------- PDF 导出
def export_pdf(docx_path: str, pdf_path: str):
    """Word COM 导出 PDF；返回页数，失败返回 None（不阻塞主流程）。

    双引擎兜底：本机 gen_py 缓存曾损坏（"module 'win32com.gen_py.…' has no attribute
    'CLSIDToClassMap'"），gencache 一挂整个 --check 就崩。故先动态 Dispatch + SaveAs，
    失败再退 gencache。

    两个 2026-12 踩过的坑，这里都兜住：
    ① 解释器缺 win32com（默认 python 就不是 venv）→ 以前静默 return None，随后
       measure() 打不开 PDF 抛 FileNotFoundError，看起来像脚本坏了。现在直接说清换哪个解释器。
    ② 目标 PDF 被阅读器/预览面板占用 → os.remove 抛 PermissionError。改为先写临时文件
       再 os.replace 原子替换；替换也失败就把临时件留成 *_new.pdf 并提示，绝不静默丢结果。
    """
    try:
        import win32com.client as win32
    except Exception:
        print("PDF_EXPORT_SKIPPED：当前解释器没有 win32com/pywin32")
        print("  现用解释器：%s" % sys.executable)
        print("  请换用带 pywin32 的 venv，例如：")
        print("  %s/../envs/default/Scripts/python.exe" % os.path.dirname(os.path.dirname(sys.executable)))
        print("  （不影响 docx 生成，只是跳过 PDF 校验）")
        return None

    tmp_pdf = pdf_path + ".tmp%d.pdf" % os.getpid()
    try:
        for mode in ("dynamic", "gencache"):
            word = None
            try:
                if mode == "dynamic":
                    word = win32.Dispatch("Word.Application")
                else:
                    word = win32.gencache.EnsureDispatch("Word.Application")
                word.Visible = False
                try:
                    word.DisplayAlerts = 0
                except Exception:
                    pass
                doc = word.Documents.Open(os.path.abspath(docx_path))
                doc.SaveAs(os.path.abspath(tmp_pdf), FileFormat=17)
                pages = doc.ComputeStatistics(2)
                doc.Close(0)
                # 原子替换：目标被占用时 os.replace 会失败，退成 *_new.pdf
                try:
                    os.replace(tmp_pdf, pdf_path)
                except OSError as e:
                    alt = pdf_path[:-4] + "_new.pdf" if pdf_path.lower().endswith(".pdf") else pdf_path + "_new.pdf"
                    try:
                        os.replace(tmp_pdf, alt)
                        print("PDF_EXPORT_NOTE：目标 PDF 被占用（%s），已另存为 %s" % (e, os.path.basename(alt)))
                    except OSError:
                        print("PDF_EXPORT_NOTE：目标 PDF 被占用且无法改名，临时件保留在 %s" % tmp_pdf)
                        return None
                return pages
            except Exception as e:
                print("PDF_EXPORT_FAILED(%s) %s" % (mode, e))
            finally:
                if word is not None:
                    try:
                        word.Quit()
                    except Exception:
                        pass
        return None
    finally:
        if os.path.exists(tmp_pdf):
            try:
                os.remove(tmp_pdf)
            except OSError:
                pass


# ---------------------------------------------------------------- 实测
def measure(pdf_path: str) -> dict:
    """读 PDF 实测：页数 / 落款位置 / 章 bbox / 正文最后一行 / 末页文字量"""
    res = {"pages": None, "page_w": None, "page_h": None, "unit_page": None,
           "unit_y": None, "seal_page": None, "seal_bbox": None,
           "last_body_bottom": None, "last_page_chars": None}
    try:
        import pymupdf
    except Exception:
        res["note"] = "未安装 pymupdf，跳过版面目检"
        return res
    if not os.path.exists(pdf_path):
        res["note"] = "PDF 不存在（可能被占用、已另存为 *_new.pdf），跳过版面目检"
        return res
    d = pymupdf.open(pdf_path)
    res["pages"] = len(d)
    res["page_w"], res["page_h"] = d[0].rect.width, d[0].rect.height
    for pno, page in enumerate(d, 1):
        bodies = []
        for b in page.get_text("blocks"):
            t = b[4].strip()
            if not t:
                continue
            bodies.append((b[1], b[3], t))
            if t.startswith(UNIT_KEY) and b[1] > 150 and res["unit_y"] is None:
                res["unit_page"] = pno
                res["unit_y"] = b[1]
        if pno == res["unit_page"] and bodies:
            above = [y1 for (y0, y1, t) in bodies
                     if y1 <= (res["unit_y"] or 1e9) and y0 > 150]
            res["last_body_bottom"] = max(above) if above else None
        for info in page.get_image_info():
            x0, y0, x1, y1 = info["bbox"]
            # 红章是页内大图（≈5.7×8.1cm ≈ 162×229pt）；页眉 LOGO 是左上角窄条
            if (x1 - x0) > 100 and (y1 - y0) > 100:
                res["seal_page"] = pno
                res["seal_bbox"] = [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)]
    res["last_page_chars"] = len(d[-1].get_text().strip())
    return res


def fit_seal(docx_path: str, pdf_path: str, seal_above: float = 105, iters: int = 4):
    """章位自动校准：让"章顶 ≈ 落款顶 - seal_above"，章在页内且不压正文。

    positionV 是 relativeFrom=paragraph 的固定偏移：正文变长章整体下移、顶出页底；变短则
    章盖住正文。这里导出 PDF 实测后迭代改 v_offset（**尺寸绝不动**），返回最终实测值与迭代日志。
    """
    log = []
    m = None
    for i in range(iters):
        export_pdf(docx_path, pdf_path)
        m = measure(pdf_path)
        if not m.get("seal_bbox") or m.get("unit_y") is None:
            log.append({"iter": i, "note": "未测得章或落款，跳过校准"})
            break
        target = m["unit_y"] - seal_above
        delta = target - m["seal_bbox"][1]
        log.append({"iter": i, "unit_y": round(m["unit_y"], 1),
                    "seal_top": m["seal_bbox"][1], "delta": round(delta, 1)})
        if abs(delta) < 6:
            break
        d = docx.Document(docx_path)
        cur = get_voffset(d)
        if cur is None:
            break
        set_voffset(d, int(cur + delta * EMU_PER_PT))
        d.save(docx_path)
    return m, log


# ---------------------------------------------------------------- 校验
def scan_words(docx_path: str, must, forbid):
    d = docx.Document(docx_path)
    txt = "\n".join(p.text for p in d.paragraphs)
    for t in d.tables:
        for r in t.rows:
            txt += "\n" + " | ".join(c.text for c in r.cells)
    miss = [w for w in (must or []) if w not in txt]
    hit = [w for w in (forbid or []) if w in txt]
    return {"must_missing": miss, "forbidden_hit": hit,
            "ok": not miss and not hit}


def check_docx(docx_path: str, spec: dict, m: dict) -> dict:
    res = {"ok": True, "fail": [], "warn": []}
    pages = m.get("pages")
    res["pages"] = pages
    sb = m.get("seal_bbox")
    if sb and m.get("page_h"):
        if sb[0] < 0 or sb[1] < 0 or sb[2] > m["page_w"] + 1 or sb[3] > m["page_h"] + 1:
            res["fail"].append("红章越出页面：%s (页面 %sx%s)"
                               % (sb, m["page_w"], m["page_h"]))
    if sb and m.get("last_body_bottom") is not None:
        gap = round(sb[1] - m["last_body_bottom"], 1)
        res["seal_body_gap"] = gap
        if gap < 4:
            res["fail"].append("红章压住正文最后一行（gap=%.1fpt）" % gap)
        elif gap < 8:
            res["warn"].append("红章与正文几乎贴住（gap=%.1fpt）" % gap)
    if pages and pages > 2:
        res["fail"].append("页数 %d > 2，往来函应控制在一/两页" % pages)
    elif pages == 2 and (m.get("last_page_chars") or 0) < 60:
        res["warn"].append("第 2 页几乎只有落款（%d 字），可用 sections[].page_break 把整节推到次页"
                           % (m.get("last_page_chars") or 0))
    w = scan_words(docx_path,
                   (spec.get("checks") or {}).get("must"),
                   (spec.get("checks") or {}).get("forbid"))
    res["word_check"] = w
    if w["must_missing"]:
        res["fail"].append("缺必含词：%s" % w["must_missing"])
    if w["forbidden_hit"]:
        res["fail"].append("命中禁用词：%s" % w["forbidden_hit"])
    res["ok"] = not res["fail"]
    return res


def main():
    ap = argparse.ArgumentParser(description="往来函改写生成器（保留页眉与红章）")
    ap.add_argument("--spec", required=True, help="letter.json 路径或内联 JSON")
    ap.add_argument("--out", help="输出 docx（覆盖 spec.out）")
    ap.add_argument("--pdf", default="", help="导出的 PDF 路径，默认同名 .pdf")
    ap.add_argument("--dry-run", action="store_true", help="只演算，不落盘")
    ap.add_argument("--check", action="store_true", help="生成后导 PDF 校验页数/章位/残留词")
    ap.add_argument("--no-fit-seal", action="store_true", help="关闭章位自动校准（只校验不移章）")
    ap.add_argument("--seal-above", type=float, default=None,
                    help="章顶距落款顶的磅数（默认取 spec.seal.seal_above，再默认 105）")
    a = ap.parse_args()

    spec = load_spec(a.spec)
    if a.out:
        spec["out"] = a.out
    rep = build(spec, dry_run=a.dry_run)
    ok = True

    if not a.dry_run and a.check:
        out = spec["out"]
        pdf = a.pdf or os.path.splitext(out)[0] + ".pdf"
        seal_cfg = spec.get("seal", {}) or {}
        seal_above = a.seal_above if a.seal_above is not None else seal_cfg.get("seal_above", 105)
        auto_fit = (seal_cfg.get("auto_fit", True) and not a.no_fit_seal
                    and seal_cfg.get("keep", True) is not False)
        if auto_fit:
            m, fit_log = fit_seal(out, pdf, seal_above=seal_above)
            rep["seal_fit"] = fit_log
        else:
            export_pdf(out, pdf)
            m = measure(pdf)
        rep["pdf"] = pdf
        rep["pdf_check"] = m
        chk = check_docx(out, spec, m)
        rep["word_check"] = chk.get("word_check")
        rep["seal_body_gap"] = chk.get("seal_body_gap")
        rep["warnings"] += chk["warn"]
        if chk["fail"]:
            rep["fail"] = chk["fail"]
            ok = False
        # 章尺寸真实比对（铁律：改了就失败）
        t_ext, o_ext = seal_extent(spec["template"]), seal_extent(out)
        rep["seal_size_unchanged"] = (t_ext is not None and t_ext == o_ext)
        rep["seal_extent"] = {"template": t_ext, "out": o_ext}
        if not rep["seal_size_unchanged"]:
            rep["fail"] = rep.get("fail", []) + ["红章尺寸被改动（铁律）"]
            ok = False

    rep["ok"] = ok
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    print("REPORT_JSON " + json.dumps(rep, ensure_ascii=False))
    sys.exit(0 if ok else 2)


if __name__ == "__main__":
    main()
