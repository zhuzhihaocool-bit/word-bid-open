# -*- coding: utf-8 -*-
"""build_envelope_set.py — 投标「封套组」生成器（外包封 + 内包封，一次出多页）

与 build_envelope.py 的分工：
  - build_envelope.py  → 单页封套（一正一副合装、或只有一层包封的项目）
  - build_envelope_set.py（本脚本）→ **分装 + 外包封** 的项目，一次生成多张：
        外包封 1 张 + 内包封 N 张（正本 / 副本 / 开标一览表 …）

何时用本脚本：招标文件出现"正本、所有副本、开标一览表分别装在三个内层信封中，
所有投标文件再用一个外包封进行密封"这类条款。判据见 references/sealed-envelope.md
§一「第四道闸门」。

为什么不做成手工复制改字：封套是废标高风险件，且四张之间只有标题不同，
手工复制最容易漏改上一项目名称/编号/开标时间。本脚本把项目字段集中喂一次，
四页共用，并在 --check 里断言页数与残留。

用法（venv python，需 pywin32 才能做 --check）:
  python build_envelope_set.py --info info.json --out 密封封套.docx
  python build_envelope_set.py --info info.json --dry-run
  python build_envelope_set.py --info info.json --out 密封封套.docx --check \\
      --forbid "某项目,某项目编号,上一项目名称"

info.json:
{
  "project": {
    "name": "天津和平城市发展集团有限公司第三方评估机构甄选项目",
    "no": "0615-2643061461127",
    "open_time": "2026年12月4日9:00",
    "bid_date": "2026年12月4日",
    "seal_text": "“于{open_time}正式开标之前不准启封”"
  },
  "company": {"authorized_rep": "张三", "rep_title": "项目经理"},   // 缺省读 assets/company.json
  "envelopes": [
    {"title": "投 标 文 件", "note": ["（本封套封装内容：内层密封件共 3 包）",
                                    "投标文件正本 1 份　投标文件副本 2 份　开标一览表 1 份"]},
    {"title": "投 标 文 件", "subtitle": "（正　本）",
     "note": ["（本封套封装内容：投标文件正本 1 份；电子投标文件 2 份）"]},
    {"title": "投 标 文 件", "subtitle": "（副　本）",
     "note": ["（本封套封装内容：投标文件副本 2 份）"]},
    {"title": "开 标 一 览 表",
     "note": ["（本封套单独密封，用于开标唱标；内含开标一览表 1 份）"]}
  ]
}

envelopes 每项可选键：
  title      大字标题（必填）
  subtitle   标题下的副行，如"（正　本）"
  rows       信息行白名单，默认全 7 行；如 ["name","no","bidder","address"] 只出 4 行
  skip       信息行黑名单（比 rows 优先）
  note       底部说明行（字符串数组）
  seal_text  覆盖 project.seal_text
  seal_tail  末行"密封处加盖公章及法人章"（默认出，设 false 关掉）

版式来源：历史件 `某国企单位/密封封套-某国企单位-ctzx-2026-137号.docx`
（无外框、宋体大字、顶底各一行"•••••• 密 •••••• 封 •••••• 条 ••••••"、
 项目信息逐行左对齐、末行密封说明）。用户明令：版式类文件照历史同型件，禁自创。

退出码: 0=成功；2=失败（页数不符 / 残留词命中 / 必填缺失 / 转 PDF 失败）
"""
import os
import sys
import json
import argparse

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(os.path.dirname(HERE), "assets")
DEFAULT_COMPANY = os.path.join(ASSETS, "company.json")

SEAL_LINE = "•••••• 密 •••••• 封 •••••• 条 ••••••"
FONT = "宋体"
FONT_TITLE = "宋体"

# 版面常量（照历史件实测，勿随手改）
SZ_TITLE = 40          # 大字标题
SZ_SUB = 18            # （正　本）
SZ_INFO = 14           # 项目信息
SZ_SEAL = 13           # 密/封/条
SZ_NOTE = 11           # 底部说明
MARGIN_TB = 2.4        # cm
MARGIN_LR = 2.6

ALL_ROWS = ("name", "no", "bidder", "address", "rep", "phone", "date")
ALIGN = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
         "right": WD_ALIGN_PARAGRAPH.RIGHT, "just": WD_ALIGN_PARAGRAPH.JUSTIFY}


def P(doc, text="", size=14, bold=False, font=FONT, align="left",
      before=0, after=0, spacing=1.0, char_spacing=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = spacing
    pf.alignment = ALIGN[align]
    if text:
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.name = font
        r._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font)
        if char_spacing:
            rPr = r._element.get_or_add_rPr()
            sp = rPr.makeelement(qn("w:spacing"), {qn("w:val"): str(char_spacing)})
            rPr.append(sp)
    return p


def load_json(path):
    with open(path, encoding="utf-8-sig") as f:
        return json.load(f)


def load_company(path=None):
    path = path or DEFAULT_COMPANY
    if not os.path.exists(path):
        raise SystemExit("找不到公司信息源：%s" % path)
    return load_json(path)


def merge_company(base, override):
    c = dict(base)
    c.update({k: v for k, v in (override or {}).items() if not k.startswith("_")})
    return c


def rows_of(project, company, env):
    """按白/黑名单构造信息行；字段值一律来自 project/company，不在这里硬编码。"""
    vals = {
        "name": ("项目名称：", project.get("name", "")),
        "no": ("项目编号：", project.get("no", "")),
        "bidder": ("投标人名称：", company.get("name", "")),
        "address": ("投标人地址：", company.get("address", "")),
        "rep": ("投标代表人：", "%s　职务：%s" % (company.get("authorized_rep", ""),
                                              company.get("rep_title", "项目经理"))),
        "phone": ("联系方式：", company.get("phone", "")),
        "date": ("投标日期：", project.get("bid_date", "")),
    }
    keys = env.get("rows") or list(ALL_ROWS)
    skip = set(env.get("skip") or [])
    out = []
    for k in keys:
        if k in skip or k not in vals:
            continue
        out.append(vals[k])
    return out


def parse_open_time(s):
    """'2026年12月4日9:00' → '2026 年 12 月 4 日 09 时 00 分'（封套惯用写法）"""
    import re
    m = re.match(r"\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*(\d{1,2})\s*[:：]\s*(\d{1,2})", s or "")
    if not m:
        return s
    y, mo, d, hh, mm = m.groups()
    return "%s 年 %s 月 %s 日 %02d 时 %02d 分" % (y, mo, d, int(hh), int(mm))


def build_page(doc, project, company, env, first=False):
    if not first:
        doc.add_page_break()

    seal_text = env.get("seal_text") or project.get("seal_text") or "“于{open_time}正式开标之前不准启封”"
    seal_text = seal_text.format(open_time=parse_open_time(project.get("open_time", "")))

    # 顶部密封条
    P(doc, SEAL_LINE, SZ_SEAL, bold=True, align="center", before=6, after=30)

    # 大字标题
    P(doc, env.get("title", "投 标 文 件"), SZ_TITLE, align="center", before=4, after=12,
      char_spacing=60)

    sub = env.get("subtitle")
    if sub:
        P(doc, sub, SZ_SUB, align="center", before=2, after=8)

    P(doc, "", 10, after=26)

    for label, value in rows_of(project, company, env):
        P(doc, label + value, SZ_INFO, before=0, after=14)

    P(doc, "", 10, after=22)

    # 不得启封
    P(doc, seal_text, 15, bold=True, align="center", before=0, after=14)

    # 底部说明
    for t in (env.get("note") or []):
        P(doc, t, SZ_NOTE, align="center", before=0, after=6)

    # 底部密封条
    P(doc, "", 10, after=26)
    P(doc, SEAL_LINE, SZ_SEAL, bold=True, align="center", before=0, after=8)
    if env.get("seal_tail", True):
        P(doc, env.get("seal_tail_text") or "密封处加盖公章及法人章", SZ_NOTE, align="center")


def build(info, company, out, dry_run=False):
    project = info.get("project") or {}
    if not project.get("name"):
        raise SystemExit("info.project.name 必填")
    envs = info.get("envelopes") or [{"title": "投 标 文 件"}]

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(MARGIN_TB)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(MARGIN_LR)
    sec.right_margin = Cm(MARGIN_LR)

    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(14)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    for i, env in enumerate(envs):
        build_page(doc, project, company, env, first=(i == 0))

    rep = {"envelopes": [], "dry_run": dry_run, "out": out}
    for i, env in enumerate(envs, 1):
        rep["envelopes"].append({
            "page": i,
            "title": env.get("title", ""),
            "subtitle": env.get("subtitle", ""),
            "rows": [lab for lab, _ in rows_of(project, company, env)],
            "notes": len(env.get("note") or []),
        })
    if dry_run:
        return rep
    doc.save(out)
    rep["saved"] = out
    rep["size"] = os.path.getsize(out)
    return rep


def export_pdf(docx_path, pdf_path):
    """Word COM 转 PDF；目标被占用时先写临时件再原子替换。返回页数或 None。"""
    try:
        import win32com.client as win32
    except Exception:
        print("PDF_EXPORT_SKIPPED：当前解释器没有 win32com，跳过页数校验")
        print("  现用解释器：%s" % sys.executable)
        return None
    tmp = pdf_path + ".tmp%d.pdf" % os.getpid()
    try:
        word = win32.Dispatch("Word.Application")
        word.Visible = False
        try:
            word.DisplayAlerts = 0
        except Exception:
            pass
        d = word.Documents.Open(os.path.abspath(docx_path))
        d.SaveAs(os.path.abspath(tmp), FileFormat=17)
        pages = d.ComputeStatistics(2)
        d.Close(0)
        word.Quit()
        try:
            os.replace(tmp, pdf_path)
        except OSError as e:
            alt = pdf_path[:-4] + "_new.pdf"
            try:
                os.replace(tmp, alt)
                print("PDF_EXPORT_NOTE：目标 PDF 被占用（%s），已另存 %s" % (e, os.path.basename(alt)))
            except OSError:
                print("PDF_EXPORT_NOTE：目标被占用且无法改名，临时件 %s" % tmp)
                return None
        return pages
    except Exception as e:
        print("PDF_EXPORT_FAILED %s" % e)
        return None
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def main():
    ap = argparse.ArgumentParser(description="投标封套组生成器（外包封+内包封）")
    ap.add_argument("--info", required=True, help="info.json 路径")
    ap.add_argument("--out", default="", help="输出 docx")
    ap.add_argument("--company", default="", help="公司信息源，默认 assets/company.json")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--check", action="store_true", help="转 PDF 断言页数+扫残留")
    ap.add_argument("--forbid", default="", help="逗号分隔的残留词")
    a = ap.parse_args()

    info = load_json(a.info)
    company = merge_company(load_company(a.company or None), info.get("company"))
    out = a.out or info.get("out")
    if not out:
        raise SystemExit("请给 --out 或在 info.json 里写 out")

    rep = build(info, company, out, dry_run=a.dry_run)
    ok = True

    if not a.dry_run and a.check:
        pdf = os.path.splitext(out)[0] + ".pdf"
        pages = export_pdf(out, pdf)
        rep["pdf"] = pdf
        rep["pages"] = pages
        expect = len(info.get("envelopes") or [1])
        if pages is None:
            rep.setdefault("fail", []).append("转 PDF 失败，未能校验页数")
            ok = False
        elif pages != expect:
            rep.setdefault("fail", []).append("页数 %s ≠ 封套数 %s" % (pages, expect))
            ok = False

        forbid = [w.strip() for w in (a.forbid or "").split(",") if w.strip()]
        if forbid:
            d = Document(out)
            txt = "\n".join(p.text for p in d.paragraphs)
            hit = [w for w in forbid if w in txt]
            rep["forbidden_hit"] = hit
            if hit:
                rep.setdefault("fail", []).append("残留旧信息：%s" % ", ".join(hit))
                ok = False

    rep["ok"] = ok
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    print("REPORT_JSON " + json.dumps(rep, ensure_ascii=False))
    sys.exit(0 if ok else 2)


if __name__ == "__main__":
    main()
