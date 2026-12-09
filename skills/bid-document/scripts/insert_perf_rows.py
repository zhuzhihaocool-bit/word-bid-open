#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
insert_perf_rows.py — 业绩表行追加 + 证明材料页插入（格式完全复刻）

为什么需要这个脚本：
  业绩表加几行看似简单，实际有三个必然踩到的坑，手改一次崩一次：
    1. 跨页断裂：多行表格某行被拆到两页，上半页空白、下半页接着写
    2. 列宽被压：加行后 Word 重排列宽，"证明材料页码"这类窄列被压得显示不下
    3. 页码域漂移：页码列若是 PAGEREF 域，插行后引用错位（曾把业绩6显示成81）
  本脚本把三件事一起处理：cantSplit + tblLayout=fixed 统一列宽 + 页码回填纯数字。

用法：
  python insert_perf_rows.py --docx <标书.docx> --config perf.json --dry-run
  python insert_perf_rows.py --docx <标书.docx> --config perf.json
  python insert_perf_rows.py --docx <标书.docx> --config perf.json --pages 79,80,81

config JSON：
  {
    "table_hint": "用户单位名称",     // 表头含此串的表=业绩表（默认即此值）
    "col_widths": [420,1420,3320,1180,780,1192],   // 可选，默认按版心14.66cm分配
    "rows": [
      {"seq":"7","client":"委托方","content":"项目内容","contact":"联系人","amount":"金额"}
    ],
    "evidence": [
      {"heading":"业绩7　标题文字","images":["perf7.png","perf7_2.png"]}
    ]
  }
  evidence 的 heading 须与文档中已有 Heading 3 文本一致（或将被新建）。
  图片按现有 VML 格式插入：421.55pt×595.75pt，A4 比例，居中 keepNext，一图一页。

退出码：0 全 PASS / 1 有 WARN / 2 有 FAIL
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import re
import shutil
import sys
from datetime import datetime

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
VML_NS = "urn:schemas-microsoft-com:vml"
OFFICE_NS = "urn:schemas-microsoft-com:office:office"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# 证明材料页固定尺寸（与既有 6 项业绩完全一致）
IMG_W = "421.55pt"
IMG_H = "595.75pt"

DEFAULT_COL_WIDTHS = [420, 1420, 3320, 1180, 780, 1192]  # 合计 8312twips = 14.66cm 版心


def qn(tag):
    from docx.oxml.ns import qn as _qn
    return _qn(tag)


def log(msg, level="INFO"):
    print(f"[{level}] {msg}")


# ------------------------------------------------------------------ 表格操作
def find_perf_table(doc, hint):
    for t in doc.tables:
        try:
            hdr = " ".join(c.text.strip() for c in t.rows[0].cells)
        except Exception:  # noqa: BLE001
            continue
        if hint in hdr:
            return t
    return None


def set_cell_text(cell, text):
    """替换单元格文字，保留首段格式，并清除首行缩进（表格继承正文缩进的坑）"""
    paras = cell.paragraphs
    if not paras:
        cell.add_paragraph(text)
        return
    p0 = paras[0]
    if p0.runs:
        p0.runs[0].text = text
        for r in p0.runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        p0.add_run(text)
    for extra in paras[1:]:
        extra._element.getparent().remove(extra._element)
    # 首行缩进必须同时写 firstLine 与 firstLineChars，只写前者无效
    pPr = p0._p.find(qn("w:pPr"))
    if pPr is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            ind.set(qn("w:firstLine"), "0")
            ind.set(qn("w:firstLineChars"), "0")


def ensure_cant_split(row):
    """整行不跨页——比加大固定行高更稳"""
    from docx.oxml import OxmlElement
    tr = row._tr
    trPr = tr.find(qn("w:trPr"))
    if trPr is None:
        trPr = OxmlElement("w:trPr")
        tr.insert(0, trPr)
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def ensure_fixed_layout(table, widths):
    """列宽 fixed —— 必须在 tblCellMar / tblLook 之前插入 tblLayout"""
    from docx.oxml import OxmlElement
    ncol = len(widths)
    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        cols = grid.findall(qn("w:gridCol"))
        for gc, w in zip(cols, widths):
            gc.set(qn("w:w"), str(w))
        # 列数不足时补 gridCol
        while len(cols) < ncol and cols:
            gc = copy.deepcopy(cols[-1])
            grid.append(gc)
            gc.set(qn("w:w"), str(widths[len(cols)]))
            cols = grid.findall(qn("w:gridCol"))

    for row in table.rows:
        for ci, cell in enumerate(row.cells):
            if ci >= ncol:
                break
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.insert(0, tcW)
            tcW.set(qn("w:w"), str(widths[ci]))
            tcW.set(qn("w:type"), "dxa")

    tblPr = table._tbl.tblPr
    lay = tblPr.find(qn("w:tblLayout"))
    if lay is None:
        lay = OxmlElement("w:tblLayout")
        mar = tblPr.find(qn("w:tblCellMar"))
        look = tblPr.find(qn("w:tblLook"))
        ref = mar if mar is not None else look
        if ref is not None:
            ref.addprevious(lay)
        else:
            tblPr.append(lay)
    lay.set(qn("w:type"), "fixed")


def append_rows(table, rows):
    """按末行格式克隆追加行。克隆源必须是数据末行，不能是合计/表头。"""
    from docx.table import _Row
    if len(table.rows) < 2:
        raise RuntimeError("表格至少要有表头和一行数据才能克隆格式")
    src_row = table.rows[-1]
    anchor = src_row
    added = []
    for rec in rows:
        new_tr = copy.deepcopy(src_row._tr)
        anchor._tr.addnext(new_tr)
        row = _Row(new_tr, table)
        vals = [rec.get("seq", ""), rec.get("client", ""), rec.get("content", ""),
                rec.get("contact", ""), rec.get("amount", ""), rec.get("page", "")]
        for ci, cell in enumerate(row.cells):
            if ci < len(vals):
                set_cell_text(cell, vals[ci])
        added.append(row)
        anchor = row
    return added


def fill_pages(table, pages):
    """页码列回填纯数字。清掉原 PAGEREF 域，避免插行后引用漂移。"""
    if not pages:
        return 0
    from docx.oxml import OxmlElement
    from lxml import etree
    n = 0
    for i, pg in enumerate(pages):
        ri = i + 1
        if ri >= len(table.rows):
            break
        cells = table.rows[ri].cells
        if len(cells) < 6:
            continue
        tc = cells[5]._tc
        for p_el in tc.findall(qn("w:p")):
            tc.remove(p_el)
        # 借用同行"金额"列的段落格式
        srcp = cells[4].paragraphs[0]._p
        newp = etree.fromstring(etree.tostring(srcp))
        for ch in list(newp):
            if ch.tag != qn("w:pPr"):
                newp.remove(ch)
        r = etree.SubElement(newp, "{%s}r" % W_NS)
        t_el = etree.SubElement(r, "{%s}t" % W_NS)
        t_el.text = str(pg)
        tc.append(newp)
        n += 1
    return n


# ------------------------------------------------------------------ 证明材料页
def insert_evidence(doc, heading_text, images):
    """在指定 Heading 3 之后插入图片页（VML 格式，与既有业绩页一致）"""
    from docx.oxml import OxmlElement
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    from lxml import etree

    paras = doc.paragraphs
    anchor = None
    want = heading_text.strip()
    # 精确匹配优先：先找完全相等，再退回"以该串开头"。
    # 只用子串会踩坑——"业绩7" 会命中 "业绩7　…" 也会命中 "业绩70"，插错位置。
    for i, p in enumerate(paras):
        if p.style.name == "Heading 3" and p.text.strip() == want:
            anchor = p
            break
    if anchor is None:
        for i, p in enumerate(paras):
            if p.style.name == "Heading 3" and p.text.strip().startswith(want):
                anchor = p
                break
    if anchor is None:
        log(f"未找到标题「{heading_text}」，跳过证明材料插入", "WARN")
        return 0, "heading-not-found"

    # 找一个已有图片段作格式模板（必须排除目标标题自身，否则会拿它自己的图当模板）
    tpl_img_p = None
    for i, p in enumerate(paras):
        if p.style.name != "Heading 3" or p is anchor:
            continue
        if i + 1 < len(paras) and "pict" in paras[i + 1]._p.xml:
            tpl_img_p = paras[i + 1]._p
            break

    anchor_el = anchor._p
    # 若标题下已有图片段，锚点移到最后一个图片段之后
    nxt = anchor_el.getnext()
    while nxt is not None and nxt.tag == qn("w:p") and "pict" in etree.tostring(nxt).decode("utf-8", "ignore"):
        anchor_el = nxt
        nxt = nxt.getnext()

    inserted = 0
    shape_seq = 9000
    for img in images:
        if not os.path.isfile(img):
            log(f"图片不存在：{img}", "WARN")
            continue
        # 新建段落
        if tpl_img_p is not None:
            new_p_el = copy.deepcopy(tpl_img_p)
            for pic in new_p_el.findall(".//" + qn("w:pict")):
                pic.getparent().remove(pic)
            for r_el in new_p_el.findall(qn("w:r")):
                if len(r_el.findall(qn("w:pict"))) == 0 and not (r_el.findtext(qn("w:t")) or "").strip():
                    new_p_el.remove(r_el)
        else:
            new_p_el = etree.SubElement(anchor_el.getparent(), "{%s}p" % W_NS)
            pPr = etree.SubElement(new_p_el, "{%s}pPr" % W_NS)
            keep = etree.SubElement(pPr, "{%s}keepNext" % W_NS)
            ind = etree.SubElement(pPr, "{%s}ind" % W_NS)
            ind.set("{%s}firstLine" % W_NS, "0")
            ind.set("{%s}firstLineChars" % W_NS, "0")
            jc = etree.SubElement(pPr, "{%s}jc" % W_NS)
            jc.set("{%s}val" % W_NS, "center")

        anchor_el.addnext(new_p_el)
        anchor_el = new_p_el

        para = Paragraph(new_p_el, anchor)
        run = para.add_run()
        rPr = OxmlElement("w:rPr")
        rPr.append(OxmlElement("w:noProof"))
        run._r.insert(0, rPr)

        shape_seq += 1
        rel_id, _ = doc.part.get_or_add_image(img)
        pict = OxmlElement("w:pict")
        shape = etree.SubElement(pict, "{%s}shape" % VML_NS)
        shape.set("id", "perfimg%d" % shape_seq)
        shape.set("{%s}spid" % OFFICE_NS, "_x0000_i%d" % shape_seq)
        shape.set("type", "#_x0000_t75")
        shape.set("style", "width:%s;height:%s;visibility:visible;mso-wrap-style:square" % (IMG_W, IMG_H))
        idata = etree.SubElement(shape, "{%s}imagedata" % VML_NS)
        idata.set("{%s}id" % R_NS, rel_id)
        idata.set("{%s}title" % OFFICE_NS, "")
        run._r.append(pict)
        inserted += 1
    return inserted, "ok"


# ------------------------------------------------------------------ dry-run 预览
def preview(doc, hint, rows, evidence, pages):
    table = find_perf_table(doc, hint)
    if table is None:
        log(f"未找到表头含「{hint}」的表格", "FAIL")
        return False
    print("\n" + "=" * 68)
    print("【将追加的表格行】")
    print("=" * 68)
    print(f"目标表：{len(table.rows)} 行 × {len(table.columns)} 列")
    print(f"现末行：{[' '.join(c.text.strip().split()) for c in table.rows[-1].cells]}")
    print(f"\n将追加 {len(rows)} 行：")
    for n, r in enumerate(rows, 1):
        print(f"  {n}. {r.get('seq','')} | {r.get('client','')[:26]} | "
              f"{r.get('content','')[:40]}… | {r.get('amount','')}")

    print("\n" + "=" * 68)
    print("【将插入的证明材料】")
    print("=" * 68)
    if not evidence:
        print("  （无）")
    for e in evidence:
        hit = any(p.style.name == "Heading 3" and e.get("heading", "").strip() in p.text.strip()
                  for p in doc.paragraphs)
        print(f"  {'✓' if hit else '✗'} {e.get('heading','')[:56]}")
        for img in e.get("images", []):
            ok = os.path.isfile(img)
            print(f"      {'✓' if ok else '✗'} {os.path.basename(img)}"
                  f"  {os.path.getsize(img)//1024 if ok else 0}KB")
    if pages:
        print(f"\n页码回填：{pages}")
    print("=" * 68)
    return True


# ------------------------------------------------------------------ main
def main(argv=None):
    ap = argparse.ArgumentParser(description="业绩表行追加 + 证明材料页插入")
    ap.add_argument("--docx", required=True)
    ap.add_argument("--config", required=True)
    ap.add_argument("--pages", default="", help="逗号分隔页码，按 rows 顺序回填")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--no-backup", action="store_true", help="不生成 .bak 备份")
    args = ap.parse_args(argv)

    # 读取配置
    cfg_path = os.path.abspath(args.config)
    cfg_dir = os.path.dirname(cfg_path)
    with open(cfg_path, encoding="utf-8") as f:
        cfg = json.load(f)

    hint = cfg.get("table_hint", "用户单位名称")
    widths = cfg.get("col_widths") or DEFAULT_COL_WIDTHS
    rows = cfg.get("rows") or []
    evidence = cfg.get("evidence") or []
    pages = [p.strip() for p in args.pages.split(",") if p.strip()] if args.pages else []

    # 图片相对路径基于 config 同目录
    for e in evidence:
        e["images"] = [img if os.path.isabs(img) else os.path.join(cfg_dir, img)
                       for img in e.get("images", [])]

    from docx import Document

    docx_path = os.path.abspath(args.docx)
    if not os.path.isfile(docx_path):
        log(f"文件不存在：{docx_path}", "FAIL")
        return 2

    doc = Document(docx_path)

    if args.dry_run:
        ok = preview(doc, hint, rows, evidence, pages)
        print("\nDRY-RUN 完成，未做任何修改。确认后用同样的参数去掉 --dry-run 实跑。")
        return 0 if ok else 2

    # ------ 备份 ------
    if not args.no_backup:
        bak = docx_path.replace(".docx", f".bak_{datetime.now():%Y%m%d_%H%M%S}.docx")
        shutil.copy2(docx_path, bak)
        log(f"已备份：{os.path.basename(bak)}")

    # ------ 1. 追加行 ------
    table = find_perf_table(doc, hint)
    if table is None:
        log(f"未找到表头含「{hint}」的表格", "FAIL")
        return 2
    before = len(table.rows)
    append_rows(table, rows)
    log(f"表格行：{before} → {len(table.rows)}（+{len(rows)}）")

    # ------ 2. 格式加固 ------
    for r in table.rows:
        ensure_cant_split(r)
    ensure_fixed_layout(table, widths)
    log(f"已设 cantSplit 全行 + fixed 列宽 {widths}（合计 {sum(widths)}twips）")

    # ------ 3. 页码回填 ------
    if pages:
        n = fill_pages(table, pages)
        log(f"页码回填 {n} 行：{pages}")

    # ------ 4. 证明材料页 ------
    total_img = 0
    for e in evidence:
        cnt, status = insert_evidence(doc, e.get("heading", ""), e.get("images", []))
        if cnt:
            log(f"证明材料「{e.get('heading','')[:36]}」插入 {cnt} 页")
        total_img += cnt

    # ------ 5. 保存 + 回读验证 ------
    doc.save(docx_path)
    log(f"已保存：{docx_path}")

    chk = Document(docx_path)
    t2 = find_perf_table(chk, hint)
    fail = 0
    print("\n" + "=" * 68)
    print("回读验证")
    print("=" * 68)
    if t2 is None:
        log("回读未找到业绩表", "FAIL")
        fail += 1
    else:
        print(f"表格行数：{len(t2.rows)}（期望 {before + len(rows)}）")
        if len(t2.rows) != before + len(rows):
            fail += 1
        # 首行缩进复验
        bad_ind = 0
        for r in t2.rows:
            for c in r.cells:
                for p in c.paragraphs:
                    pPr = p._p.find(qn("w:pPr"))
                    if pPr is None:
                        continue
                    ind = pPr.find(qn("w:ind"))
                    if ind is None:
                        continue
                    fl = ind.get(qn("w:firstLine"))
                    flc = ind.get(qn("w:firstLineChars"))
                    if (fl and fl != "0") or (flc and flc != "0"):
                        bad_ind += 1
        print(f"表格首行缩进残留：{bad_ind} 处（应为 0）")
        if bad_ind:
            fail += 1

    # 图片段计数
    pic_cnt = 0
    for p in chk.paragraphs:
        if "pict" in p._p.xml:
            pic_cnt += 1
    print(f"文档图片段总数：{pic_cnt}")
    print("=" * 68)

    if fail:
        log(f"验证失败 {fail} 项", "FAIL")
        return 2
    log(f"全部通过（新增 {len(rows)} 行，证明图 {total_img} 页）", "PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
