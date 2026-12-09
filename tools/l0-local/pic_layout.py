# -*- coding: utf-8 -*-
"""pic_layout.py — 图片段落排版治理：居中 + 首行缩进归零 + 就地转横向节。

对应 references/pagination-and-fields.md §8（横向节）与 §9（图片居中）。

三个动作可独立使用，也可一次做完：
  --center        含图段统一设 jc=center（图片在版心内水平居中）
  --no-indent     含图段 firstLine/firstLineChars 双归零（否则居中后整体右移）
  --landscape     把「从标题A到标题B」之间的内容单独切成 A4 横向节

用法：
  python pic_layout.py --doc X.docx --center --no-indent --dry-run
  python pic_layout.py --doc X.docx --center --no-indent
  python pic_layout.py --doc X.docx --landscape --from "信用中国官网截图" --to "无关联关系声明" --dry-run

landscape 的节切分逻辑（见 §8）：
  sectPr 的语义是"在此处结束本节"，挂在**该节最后一个段落**上。
  因此：起始标题的**前一段**挂纵向 sectPr 收尾上一节；
        结束标题的**前一段**挂横向 sectPr 收尾横版节；
        并去掉起始/结束标题上的 pageBreakBefore（sectPr 自带换页，叠加会多出空白页）。
"""
import argparse
import json
import os
import re
import shutil
import sys
import zipfile

ELEM_RE = re.compile(r'<w:(?:p|tbl)\b(?:[^>]*/>|[^>]*>.*?</w:(?:p|tbl)>)', re.S)

SECT_PORTRAIT = (
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
    '<w:pgMar w:top="1270" w:right="1797" w:bottom="1213" w:left="1797" '
    'w:header="851" w:footer="992" w:gutter="0"/>'
    '<w:cols w:space="720"/><w:docGrid w:type="linesAndChars" w:linePitch="285" w:charSpace="-3449"/></w:sectPr>'
)
SECT_LANDSCAPE = (
    '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
    '<w:pgMar w:top="1080" w:right="1270" w:bottom="1080" w:left="1270" '
    'w:header="720" w:footer="720" w:gutter="0"/>'
    '<w:cols w:space="720"/><w:docGrid w:type="linesAndChars" w:linePitch="285" w:charSpace="-3449"/></w:sectPr>'
)


def ct(t):
    return "".join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', t, re.S)).strip()


def has_img(e):
    return ('v:imagedata' in e) or ('<w:drawing' in e)


def _rpr_add(rpr, fragment, after_tags):
    """按 OOXML 顺序把 fragment 插到 after_tags 中最后一个命中标签之后"""
    inner = rpr[len("<w:rPr>"):-len("</w:rPr>")]
    pos = -1
    for tag in after_tags:
        m = re.search(r'<w:%s\b[^>]*/>' % tag, inner)
        if m and m.end() > pos:
            pos = m.end()
    inner = (fragment + inner) if pos < 0 else (inner[:pos] + fragment + inner[pos:])
    return "<w:rPr>" + inner + "</w:rPr>"


def set_center(raw):
    """jc 必须在 rPr 之前（CT_PPr 顺序）"""
    if '<w:jc w:val="center"/>' in raw:
        return raw, False
    if re.search(r'<w:jc w:val="[^"]*"/>', raw):
        return re.sub(r'<w:jc w:val="[^"]*"/>', '<w:jc w:val="center"/>', raw, count=1), True
    if '<w:rPr>' in raw:
        return raw.replace('<w:rPr>', '<w:jc w:val="center"/><w:rPr>', 1), True
    if '</w:pPr>' in raw:
        return raw.replace('</w:pPr>', '<w:jc w:val="center"/></w:pPr>', 1), True
    m = re.match(r'(<w:p\b[^>]*>)', raw)
    return m.group(1) + '<w:pPr><w:jc w:val="center"/></w:pPr>' + raw[m.end(1):], True


def set_no_indent(raw):
    """firstLineChars 优先级高于 firstLine，必须双归零"""
    if re.search(r'<w:ind [^/]*/>', raw):
        new = re.sub(r'<w:ind [^/]*/>',
                     '<w:ind w:firstLineChars="0" w:firstLine="0"/>', raw, count=1)
    elif '<w:rPr>' in raw:
        new = raw.replace('<w:rPr>', '<w:ind w:firstLineChars="0" w:firstLine="0"/><w:rPr>', 1)
    elif '</w:pPr>' in raw:
        new = raw.replace('</w:pPr>', '<w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr>', 1)
    else:
        m = re.match(r'(<w:p\b[^>]*>)', raw)
        new = (m.group(1) + '<w:pPr><w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr>'
               + raw[m.end(1):])
    return new, new != raw


def insert_sect(raw, sect):
    if 'sectPr' in raw:
        return raw, False
    m = re.search(r'</w:pPr>', raw)
    if m:
        return raw[:m.start()] + sect + raw[m.start():], True
    m2 = re.match(r'(<w:p\b[^>]*>)', raw)
    return m2.group(1) + '<w:pPr>' + sect + '</w:pPr>' + raw[m2.end(1):], True


def strip_pbb(raw):
    if 'pageBreakBefore' not in raw:
        return raw, False
    return raw.replace('<w:pageBreakBefore/>', '', 1), True


def load(docx):
    z = zipfile.ZipFile(docx)
    xml = z.read("word/document.xml").decode("utf-8")
    m = re.search(r'(<w:body>)(.*?)(</w:body>)', xml, re.S)
    prefix, inner, suffix = xml[:m.start(2)], m.group(2), xml[m.end(2):]
    pos, elems = 0, []
    for mm in ELEM_RE.finditer(inner):
        elems.append([mm.group(0), inner[pos:mm.start()]])
        pos = mm.end()
    tail = inner[pos:]
    return z, prefix, elems, tail, suffix


def save(z, docx, out, prefix, elems, tail, suffix):
    new_doc = prefix + "".join(g + r for r, g in elems) + tail + suffix
    tmp = out + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in z.infolist():
            if it.filename == "word/document.xml":
                zo.writestr(it, new_doc.encode("utf-8"))
            else:
                zo.writestr(it, z.read(it.filename))
    z.close()
    if os.path.exists(out):
        os.remove(out)
    shutil.move(tmp, out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--out", default="")
    ap.add_argument("--center", action="store_true")
    ap.add_argument("--no-indent", action="store_true", dest="no_indent")
    ap.add_argument("--landscape", action="store_true")
    ap.add_argument("--from", dest="kw_from", default="", help="横版节起始标题文字")
    ap.add_argument("--to", dest="kw_to", default="", help="横版节结束标题文字（不含）")
    ap.add_argument("--dry-run", action="store_true", dest="dry_run")
    a = ap.parse_args()

    out = a.out or a.doc
    z, prefix, elems, tail, suffix = load(a.doc)
    report = {"doc": a.doc, "out": out, "dry_run": a.dry_run,
              "center": 0, "no_indent": 0, "landscape": False, "warnings": []}

    # ---- 图片段落治理 ----
    if a.center or a.no_indent:
        for it in elems:
            if not has_img(it[0]):
                continue
            e = it[0]
            changed = False
            if a.no_indent:
                e, c1 = set_no_indent(e); changed |= c1
                if c1:
                    report["no_indent"] += 1
            if a.center:
                e, c2 = set_center(e); changed |= c2
                if c2:
                    report["center"] += 1
            if changed:
                it[0] = e

    # ---- 横版节 ----
    if a.landscape:
        if not (a.kw_from and a.kw_to):
            print(json.dumps({**report, "error": "--landscape 需要 --from 与 --to"}, ensure_ascii=False))
            return 2
        i_from = i_to = None
        for i, it in enumerate(elems):
            t = ct(it[0])
            if i_from is None and t == a.kw_from:
                i_from = i
            elif i_from is not None and t == a.kw_to:
                i_to = i
                break
        if i_from is None or i_to is None:
            print(json.dumps({**report, "error": f"标题未命中 from={a.kw_from!r} to={a.kw_to!r}"},
                             ensure_ascii=False))
            return 1
        if i_to <= i_from:
            print(json.dumps({**report, "error": "结束标题在起始标题之前"}, ensure_ascii=False))
            return 1

        # ① 起始标题前一段：纵向 sectPr 收尾上一节
        j = i_from - 1
        while j >= 0 and not elems[j][0].startswith('<w:p'):
            j -= 1
        if j < 0:
            print(json.dumps({**report, "error": "起始标题前无段落可挂 sectPr"}, ensure_ascii=False))
            return 1
        elems[j][0], ok1 = insert_sect(elems[j][0], SECT_PORTRAIT)
        # ② 结束标题前一段：横向 sectPr 收尾横版节
        k = i_to - 1
        while k >= 0 and not elems[k][0].startswith('<w:p'):
            k -= 1
        elems[k][0], ok2 = insert_sect(elems[k][0], SECT_LANDSCAPE)
        # ③ 去掉起始/结束标题上的 pageBreakBefore（sectPr 已换页，叠加会多空白页）
        _, d1 = strip_pbb(elems[i_from][0]); elems[i_from][0], _ = strip_pbb(elems[i_from][0])
        _, d2 = strip_pbb(elems[i_to][0]);   elems[i_to][0], _ = strip_pbb(elems[i_to][0])

        report["landscape"] = bool(ok1 and ok2)
        report["landscape_range"] = {"from_idx": i_from, "to_idx": i_to,
                                     "portrait_on": j, "landscape_on": k,
                                     "pbb_removed": [d1, d2]}
        if not ok1 or not ok2:
            report["warnings"].append("目标段已含 sectPr，未重复插入（请确认节结构）")

    if not a.dry_run:
        save(z, a.doc, out, prefix, elems, tail, suffix)
    else:
        z.close()

    print(json.dumps(report, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
