# -*- coding: utf-8 -*-
"""p2p_fill.py — 商务/技术要求点对点应答表填充（含分组行保留、自动补行、跨页表头）。

对应 references/p2p-response-and-evidence-tables.md §二/§三。

设计要点（都是踩过的坑）：
  1. 分组行（如「（一）报价要求」，单格 gridSpan=全列）**不是数据行**，不能填应答、
     也不能当模板行复制（复制会把整行合并带过去）。
  2. 模板给的空行数常常不够（本次六类只留 8 行，实际要 14 条）→ 按需复刻行。
  3. 复刻行必须去掉 cantSplit 并把 trHeight 的 hRule 改 atLeast，
     否则多行长文本会被裁切（同 personnel 表的老坑）。
  4. 表头要打 tblHeader 才会跨页重复；但**一张表里只能有一个标题组**——
     若一张表含两个分部（列名不同），必须拆表，见 §三。
  5. 单元格内换行用 <w:br/>，不要塞 "\n"（会被当普通字符）。

JSON 输入：
{
  "table": "用户单位名称",          # 用于定位表格：任一表头文字特征
  "groups": [
     {"title": "（一）报价要求",     # 已存在的分组行文字；为空则不加分组行
      "rows": [["1.1", "招标要求…", "投标应答…", "无偏离", "备注"], ...]},
     ...
  ],
  "keep_tail_rows": 0,              # 保留原表末尾空行数（默认 0 = 清掉多余空行）
  "tblHeader": true,                # 表头设跨页重复
  "widths": [200, 1150, 1850, 750, 400, 650]   # 可选：pct 列宽（合计须=5000）
}

用法：
  python p2p_fill.py --doc X.docx --spec spec.json --dry-run
  python p2p_fill.py --doc X.docx --spec spec.json
"""
import argparse
import json
import os
import re
import shutil
import sys
import zipfile

TR_RE = re.compile(r'<w:tr\b.*?</w:tr>', re.S)
TC_RE = re.compile(r'<w:tc>.*?</w:tc>', re.S)


def ct(t):
    return "".join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', t, re.S)).strip()


def _rpr_add(rpr, fragment, after_tags):
    inner = rpr[len("<w:rPr>"):-len("</w:rPr>")]
    pos = -1
    for tag in after_tags:
        m = re.search(r'<w:%s\b[^>]*/>' % tag, inner)
        if m and m.end() > pos:
            pos = m.end()
    inner = (fragment + inner) if pos < 0 else (inner[:pos] + fragment + inner[pos:])
    return "<w:rPr>" + inner + "</w:rPr>"


def make_para(text, rpr, sz=16):
    """单元格段：缩进归零（表格段落不得继承正文首行缩进）"""
    r = rpr
    if sz:
        r = re.sub(r'<w:sz\b[^>]*/>', '', r)
        r = re.sub(r'<w:szCs\b[^>]*/>', '', r)
        r = _rpr_add(r, f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>',
                     ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "color", "spacing", "w", "kern", "position"])
    lines = str(text).split("\n")
    runs = ""
    for i, ln in enumerate(lines):
        runs += f'<w:r>{r}<w:t xml:space="preserve">{ln}</w:t></w:r>'
        if i < len(lines) - 1:
            runs += f'<w:r>{r}<w:br/></w:r>'
    return ('<w:p><w:pPr><w:widowControl/><w:adjustRightInd w:val="0"/><w:snapToGrid w:val="0"/>'
            '<w:ind w:firstLineChars="0" w:firstLine="0"/><w:jc w:val="left"/>'
            + r + '</w:pPr>' + runs + '</w:p>')


def relax_row_height(tr):
    """去掉固定行高与禁止跨页，防长文本被裁"""
    tr = tr.replace('<w:cantSplit/>', '')
    tr = re.sub(r'(<w:trHeight[^>]*w:hRule=")exact(")', r'\1atLeast\2', tr)
    return tr


def fill_row(tr, values, sz=16):
    cells = list(TC_RE.finditer(tr))
    out = tr
    for idx in range(len(cells) - 1, -1, -1):
        c = cells[idx]
        val = values[idx] if idx < len(values) else ""
        mm = re.search(r'<w:rPr>.*?</w:rPr>', c.group(0), re.S)
        rpr = mm.group(0) if mm else '<w:rPr><w:color w:val="000000"/></w:rPr>'
        tcpr = re.search(r'<w:tcPr>.*?</w:tcPr>', c.group(0), re.S)
        newtc = "<w:tc>" + (tcpr.group(0) if tcpr else "") + make_para(val, rpr, sz) + "</w:tc>"
        out = out[:c.start()] + newtc + out[c.end():]
    return relax_row_height(out)


def is_group_row(tr, ncols):
    """分组行判据：只有一个 tc，且带 gridSpan=全列"""
    cells = TC_RE.findall(tr)
    if len(cells) != 1:
        return False
    m = re.search(r'<w:gridSpan w:val="(\d+)"/>', cells[0])
    return bool(m) and int(m.group(1)) >= ncols


def add_tbl_header(tr):
    if 'tblHeader' in tr:
        return tr
    if re.search(r'<w:trPr>', tr):
        return tr.replace('</w:trPr>', '<w:tblHeader/></w:trPr>', 1)
    m = re.match(r'(<w:tr\b[^>]*>)', tr)
    return m.group(1) + '<w:trPr><w:tblHeader/></w:trPr>' + tr[m.end(1):]


def rebalance(tbl, widths):
    total = sum(widths)
    if total != 5000:
        raise ValueError(f"widths 合计必须=5000，当前 {total}")
    tbl = re.sub(r'<w:tblW w:w="\d+" w:type="pct"/>',
                 '<w:tblW w:w="5000" w:type="pct"/>', tbl, count=1)
    rows = list(TR_RE.finditer(tbl))
    for i, r in enumerate(rows):
        first_cells = len(TC_RE.findall(r.group(0)))
        if is_group_row(r.group(0), len(widths)):
            continue                      # 分组行不重排（单格跨全列）
        row = r.group(0)
        tcs = list(re.finditer(r'<w:tcW w:w="\d+" w:type="pct"/>', row))
        newrow = row
        for k in range(len(tcs) - 1, -1, -1):
            if k >= len(widths):
                continue
            c = tcs[k]
            newrow = newrow[:c.start()] + f'<w:tcW w:w="{widths[k]}" w:type="pct"/>' + newrow[c.end():]
        tbl = tbl[:r.start()] + newrow + tbl[r.end():]
    return tbl


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--out", default="")
    ap.add_argument("--spec", required=True)
    ap.add_argument("--dry-run", action="store_true", dest="dry_run")
    a = ap.parse_args()
    out = a.out or a.doc

    spec = json.load(open(a.spec, encoding="utf-8")) if os.path.exists(a.spec) \
        else json.loads(a.spec)
    key = spec.get("table", "")
    groups = spec.get("groups", [])
    widths = spec.get("widths") or []
    want_header = spec.get("tblHeader", True)

    z = zipfile.ZipFile(a.doc)
    xml = z.read("word/document.xml").decode("utf-8")
    tbls = list(re.finditer(r'<w:tbl>.*?</w:tbl>', xml, re.S))

    target = None
    for i, m in enumerate(tbls):
        rows = TR_RE.findall(m.group(0))
        if rows and key in ct(rows[0]):
            target = i
            break
    if target is None:
        print(json.dumps({"error": f"未找到含表头特征 {key!r} 的表格"}, ensure_ascii=False))
        return 1

    t = tbls[target].group(0)
    rows = TR_RE.findall(t)
    hdr = rows[0]
    ncols = len(TC_RE.findall(hdr))
    data = rows[1:]

    # 选模板行：优先第一条非分组行
    tmpl = None
    for r in data:
        if not is_group_row(r, ncols):
            tmpl = r
            break
    if tmpl is None:
        print(json.dumps({"error": "找不到可作模板的数据行"}, ensure_ascii=False))
        return 1

    group_map = {}
    for r in data:
        if is_group_row(r, ncols):
            group_map[ct(r)] = r

    new_rows = [add_tbl_header(hdr) if want_header else hdr]
    filled = 0
    missing_groups = []
    for g in groups:
        title = (g.get("title") or "").strip()
        if title:
            if title in group_map:
                new_rows.append(group_map[title])
            else:
                missing_groups.append(title)
        for vals in g.get("rows", []):
            new_rows.append(fill_row(tmpl, vals))
            filled += 1

    new_tbl = ("<w:tbl>"
               + re.search(r'<w:tblPr>.*?</w:tblPr>', t, re.S).group(0)
               + re.search(r'<w:tblGrid>.*?</w:tblGrid>', t, re.S).group(0)
               + "".join(new_rows) + "</w:tbl>")
    if widths:
        new_tbl = rebalance(new_tbl, widths)

    new_xml = xml[:tbls[target].start()] + new_tbl + xml[tbls[target].end():]

    report = {"doc": a.doc, "out": out, "dry_run": a.dry_run, "table_index": target,
              "ncols": ncols, "filled_rows": filled, "total_rows": len(new_rows),
              "groups_used": len([g for g in groups if (g.get("title") or "").strip()]),
              "groups_missing": missing_groups,
              "tblHeader": want_header, "widths": widths}
    if missing_groups:
        report["warning"] = "以下分组行在表中不存在，已跳过（请核对标题文字）"

    if not a.dry_run:
        tmp = out + ".tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
            for it in z.infolist():
                if it.filename == "word/document.xml":
                    zo.writestr(it, new_xml.encode("utf-8"))
                else:
                    zo.writestr(it, z.read(it.filename))
        z.close()
        if os.path.exists(out):
            os.remove(out)
        shutil.move(tmp, out)
    else:
        z.close()

    print(json.dumps(report, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
