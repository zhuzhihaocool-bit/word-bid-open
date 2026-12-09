#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
redate_docx.py — 批量改落款日期 + 自动产出「需重新盖章页清单」（改期专用）
================================================================================
场景：开标日期延期（或提前），全册落款日期要统一改；改完必须知道哪几页要重打重盖。

为什么不能直接对段落文本 replace：
  落款日期在 OOXML 里几乎从不放在一个 run 里，典型被拆成 6 个：
      ['2026 ', '年', ' 10 ', '月', ' 20 ', '日']
  按段落文本替换会把整段合并成一个 run —— 字号、字体、间距、居中、下划线全丢。
  本脚本用「字符偏移 → run 定位」，只改「月」后面那个 run 里的日号数字，其余一个字节不动。

为什么不能只改完就交付：
  改期会（或不会）动分页，而「需重盖页」的页码必须和最终 PDF 对得上。本脚本在同一次
  执行里：改期 → 回读校验 → 导 PDF → 逐页解析「落款页 + 页脚页码」→ 出清单，一次给全。

用法：
    # 第一步：只看会改哪些地方（默认 dry-run，不写文件）
    python redate_docx.py --doc 标书.docx --new-date 2026-10-23

    # 第二步：实改 + 导 PDF + 出盖章清单
    python redate_docx.py --doc 标书.docx --new-date 2026-10-23 --apply \
        --pdf 标书.pdf --list 需重新盖章页清单.xlsx

    # 只核：文件里现在有多少处目标日期、分布在哪
    python redate_docx.py --doc 标书.docx --new-date 2026-10-23 --scan-only

    # 盖章件（扫描 PDF）反查：核对扫描件里的落款日期是否已是新日期
    python redate_docx.py --stamped 盖章扫描件.pdf --new-date 2026-10-23

参数：
  --doc         源 docx
  --new-date    目标日期，YYYY-MM-DD（也接受 2026年10月23日）
  --old-date    只改这个旧日期（默认 自动探测：除新日期外最常见的落款日期）
  --pdf         导出的 PDF 路径（给了才出页码清单）
  --list        盖章清单 xlsx 输出路径
  --apply       真正写文件（不加则 dry-run）
  --scan-only   只统计不修改
  --stamped     改为核对盖章扫描件 PDF（OCR 依赖 rapidocr_onnxruntime，缺失则降级为提示）
  --engine      导出引擎 auto|word|wps（默认 auto：Word 优先、WPS 兜底）

退出码：0 成功；1 有需人工处置项（如跨 run 拆分失败、日期残留）；2 执行失败。
"""
import argparse
import os
import re
import shutil
import sys
import zipfile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 图片等已是压缩格式的，保持 ZIP_STORED —— 换成 deflate 会让包体积异常变化，
# 且 Word 打开虽不报错，但与原文件不一致（排查问题时误导判断）。
STORED_EXT = (".jpg", ".jpeg", ".png", ".gif", ".bmp", ".emf", ".wmf",
              ".tif", ".tiff", ".jfif", ".webp")


# ---------------------------------------------------------------- 工具

def cn_num(n):
    """11 -> 十一, 23 -> 二十三（落款偶尔用中文数字）"""
    d = "零一二三四五六七八九"
    if n < 10:
        return d[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + d[n % 10]
    return d[n // 10] + "十" + (d[n % 10] if n % 10 else "")


def parse_date(s):
    """接受 2026-10-23 / 2026/10/23 / 2026年10月23日 → (y, m, d)"""
    s = (s or "").strip()
    m = re.match(r"^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?$", s)
    if not m:
        raise ValueError("无法解析日期：%r（要 2026-10-23 或 2026年10月23日）" % s)
    return int(m.group(1)), int(m.group(2)), int(m.group(3))


def date_regex(y, m, d, allow_cn=False):
    """宽松匹配：允许数字间任意空白（含全角空格），这是 OOXML 拆 run 后的常态"""
    sp = r"[\s\u3000]*"
    pat = r"%d%s年%s%d%s月%s%d%s日" % (y, sp, sp, m, sp, sp, d, sp)
    if allow_cn:
        pat += r"|%d%s年%s%s月%s%s日" % (
            y, sp, sp, cn_num(m) if m >= 10 else "一", sp, cn_num(d))
    return re.compile(pat)


def para_text(p):
    return "".join(t.text or "" for t in p.iter(W + "t"))


# ---------------------------------------------------------------- 核心：run 级替换

def replace_in_para(p, full_pat, day_old, day_new):
    """
    在段落 p 内，把「月…日」之间那个日号从 day_old 改成 day_new。
    返回 (status, detail)：status ∈ OK / SKIP / SPLIT
      SPLIT = 日号跨 run 且不连续，需人工处理（极少见，发生在带修订/域的场景）
    """
    from lxml import etree  # 延迟导入，scan-only 时也可缺省
    ts = list(p.iter(W + "t"))
    if not ts:
        return "SKIP", "无文本"
    full = "".join(t.text or "" for t in ts)
    if not full_pat.search(full):
        return "SKIP", "无匹配"

    # 建立 run 字符区间
    spans, pos = [], 0
    for t in ts:
        s = t.text or ""
        spans.append((t, pos, pos + len(s)))
        pos += len(s)

    # 精确定位日号：只在「月」之后、「日」之前找 day_old
    m_day = re.search(r"月[\s\u3000]*(%d)(?=[\s\u3000]*日)" % day_old, full)
    if not m_day:
        return "SKIP", "形态非标准，见人工"
    a = m_day.start(1)
    b = a + len(str(day_old))

    for t, s0, s1 in spans:
        if s0 <= a and b <= s1:
            old = t.text
            x0, x1 = a - s0, b - s0
            if old[x0:x1] != str(day_old):
                return "SPLIT", "区间对不上：%r[%d:%d]=%r" % (old, x0, x1, old[x0:x1])
            t.text = old[:x0] + str(day_new) + old[x1:]
            return "OK", "%r -> %r" % (old, t.text)
    return "SPLIT", "日号被拆到多个 run，需人工"


def process_docx(path, old_d, new_d, apply=False):
    """改期主流程，返回 (报告 dict)"""
    from lxml import etree

    old_pat = date_regex(*old_d)
    new_pat = date_regex(*new_d)

    zin = zipfile.ZipFile(path)
    root = etree.fromstring(zin.read("word/document.xml"))
    paras = list(root.iter(W + "p"))

    hits_new_before = sum(1 for p in paras if new_pat.search(para_text(p)))
    rep = {"total": 0, "ok": 0, "skip": 0, "split": [], "samples": [], "already_new": hits_new_before}

    for i, p in enumerate(paras):
        txt = para_text(p)
        if not old_pat.search(txt):
            continue
        rep["total"] += 1
        st, detail = replace_in_para(p, old_pat, old_d[2], new_d[2])
        if st == "OK":
            rep["ok"] += 1
            if len(rep["samples"]) < 3:
                rep["samples"].append(detail)
        else:
            rep["split"].append((i, st, txt.strip()[:60], detail))

    # 回读校验：整篇不应再残留旧日期
    want = "%d年%d月%d日" % new_d
    remain = sum(1 for p in paras if old_pat.search(para_text(p)))
    rep["remain_old"] = remain
    rep["new_count"] = sum(1 for p in paras if new_pat.search(para_text(p)))

    if not apply:
        zin.close()
        return rep, None

    if remain:
        zin.close()
        raise RuntimeError("回读仍有 %d 处旧日期，已中止（未写入）" % remain)

    newxml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp = path + ".redate.tmp"
    with zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "word/document.xml":
                data = newxml
            ct = info.compress_type
            if info.filename.lower().endswith(STORED_EXT):
                ct = zipfile.ZIP_STORED
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = ct
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)
    zin.close()

    # 新包自检
    z2 = zipfile.ZipFile(tmp)
    bad = z2.testzip()
    n_parts_new = len(z2.namelist())
    z2.close()
    if bad:
        os.remove(tmp)
        raise RuntimeError("重建包损坏：%s" % bad)

    # 备份 + 原子替换
    bak = path + ".bak_redate"
    if not os.path.exists(bak):
        shutil.copy2(path, bak)
    os.replace(tmp, path)

    rep["written"] = True
    rep["parts"] = n_parts_new
    rep["backup"] = bak
    return rep, None


# ---------------------------------------------------------------- PDF 侧：页码抽取

def footprint_map(pdf_path):
    """建立 页脚数字 -> PDF 物理页 的映射；并返回每页文本"""
    import pymupdf
    doc = pymupdf.open(pdf_path)
    pages, foot2pdf = [], {}
    for i in range(doc.page_count):
        ls = [l.strip() for l in doc[i].get_text().split("\n") if l.strip()]
        f = [l for l in ls if re.fullmatch(r"[-\u2013\u2014]\s*\d+\s*[-\u2013\u2014]", l)]
        num = int(re.findall(r"\d+", f[0])[0]) if f else None
        pages.append({"pdf": i + 1, "foot": num, "lines": ls})
        if num is not None:
            foot2pdf.setdefault(num, i + 1)
    n = doc.page_count
    doc.close()
    return pages, foot2pdf, n


def build_page_list(pdf_path, new_d):
    """在 PDF 里找所有落款日期所在页，返回 [(pdf_page, foot_page, first_line)]"""
    pat = date_regex(*new_d, allow_cn=True)
    pages, _, _ = footprint_map(pdf_path)
    out = []
    for pg in pages:
        joined = "".join(pg["lines"])
        if pat.search(joined):
            body = [l for l in pg["lines"]
                    if not re.fullmatch(r"[-\u2013\u2014]\s*\d+\s*[-\u2013\u2014]", l)]
            out.append((pg["pdf"], pg["foot"], body[0][:46] if body else ""))
    return out


# ---------------------------------------------------------------- 盖章件核对

def verify_stamped(pdf_path, new_d, old_d=None):
    """在盖章扫描件里核对落款日期（文本层优先，无文本层走 OCR）"""
    import pymupdf
    doc = pymupdf.open(pdf_path)
    has_text = any(len(doc[i].get_text().strip()) > 20 for i in range(min(20, doc.page_count)))
    new_pat = date_regex(*new_d, allow_cn=True)
    old_pat = date_regex(*old_d) if old_d else None

    rows, ok, bad, unknown = [], 0, [], []
    if has_text:
        for i in range(doc.page_count):
            t = doc[i].get_text()
            if new_pat.search(t):
                ok += 1
                rows.append((i + 1, "新日期", ""))
            elif old_pat and old_pat.search(t):
                bad.append((i + 1, "旧日期残留"))
                rows.append((i + 1, "旧日期残留", ""))
    else:
        try:
            from rapidocr_onnxruntime import RapidOCR
        except ImportError:
            doc.close()
            return None, "扫描件无文本层，且未安装 rapidocr_onnxruntime，无法 OCR 核对"
        ocr = RapidOCR()
        for i in range(doc.page_count):
            # 落款区在页面下半部；整页 OCR 太慢，裁 y 35%~98%
            r = doc[i].rect
            clip = pymupdf.Rect(r.x0, r.y0 + r.height * 0.35, r.x1, r.y0 + r.height * 0.98)
            pix = doc[i].get_pixmap(matrix=pymupdf.Matrix(3, 3), clip=clip)
            res, _ = ocr(pix.tobytes("png"))
            txt = "".join(x[1] for x in res) if res else ""
            txt = txt.replace(" ", "")
            if new_pat.search(txt):
                ok += 1
            elif old_pat and old_pat.search(txt):
                bad.append((i + 1, "旧日期残留"))
            elif re.search(r"\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日", txt):
                unknown.append(i + 1)   # 有日期但读不清/被章压住
    doc.close()

    msg = ("核对完成：命中新日期 %d 页；旧日期残留 %d 页%s"
           % (ok, len(bad), ("；OCR 不确定 %d 页，须目视复核" % len(unknown)) if unknown else ""))
    return {"ok": ok, "bad": bad, "unknown": unknown, "rows": rows}, msg


# ---------------------------------------------------------------- 清单输出

def write_list_xlsx(path, rows, title_note):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "需重盖页码"

    ws.merge_cells("A1:E1")
    ws["A1"] = "落款日期变更 · 需重新盖章/签字页清单"
    ws["A1"].font = Font(name="微软雅黑", size=13, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:E2")
    ws["A2"] = title_note
    ws["A2"].font = Font(name="微软雅黑", size=9, color="555555")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 32

    head = ["序号", "PDF页", "页脚页码", "该页首行（便于核对）", "备注"]
    ws.append([])
    ws.append(head)
    hr = ws.max_row
    thin = Side(style="thin", color="BFBFBF")
    for c in range(1, 6):
        cell = ws.cell(row=hr, column=c)
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="C00000")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hr].height = 26

    warn = PatternFill("solid", fgColor="FFF2CC")
    for i, (pdfp, foot, first) in enumerate(rows, 1):
        foot_s = "无（封面）" if foot is None else foot
        ws.append([i, pdfp, foot_s, first, ""])
        r = ws.max_row
        for c in range(1, 6):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name="微软雅黑", size=9.5)
            cell.alignment = Alignment(horizontal="center" if c <= 3 else "left",
                                       vertical="center", wrap_text=True)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws.row_dimensions[r].height = 26

    for i, w in enumerate([5, 8, 10, 46, 22], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A%d" % (hr + 1)

    ws.append([])
    for t in [
        "说明：",
        "1) 「PDF页」= 电子文件顺序页；「页脚页码」= 打印件页脚数字（两者常有固定偏移，本表已逐页实测，勿自行换算）。",
        "2) 本表由脚本从最终 PDF 逐页解析得出，与 PDF 页码一一对应；换版重导后须重新生成，勿沿用旧表。",
        "3) 招标文件若要求「每页均加盖公章」，则全册每页都要盖，本表仅标出「因落款日期变更而必须重打重盖」的页。",
        "4) 装订须可拆（胶装/铁圈/活页）才能只换本表页；活页装订否则需整本重打。",
    ]:
        ws.append([t])
        r = ws.max_row
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        cell = ws.cell(row=r, column=1)
        cell.font = Font(name="微软雅黑", size=9.5, bold=t.endswith("："))
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 17

    wb.save(path)


def export_pdf(docx_path, pdf_path, engine="auto"):
    """Word 优先、WPS 兜底导出 PDF。已存在的 PDF 先改名让路（Word 不覆盖）。"""
    import win32com.client as wc
    if os.path.exists(pdf_path):
        prev = pdf_path.replace(".pdf", "_prev.pdf")
        if os.path.exists(prev):
            os.remove(prev)
        os.rename(pdf_path, prev)
    order = {"word": ["Word.Application"], "wps": ["Kwps.Application"],
             "auto": ["Word.Application", "Kwps.Application"]}[engine]
    last = None
    for prog in order:
        try:
            app = wc.DispatchEx(prog)
        except Exception as e:
            last = e
            continue
        try:
            app.Visible = False
            app.DisplayAlerts = 0
            doc = app.Documents.Open(os.path.abspath(docx_path), ReadOnly=False,
                                     AddToRecentFiles=False)
            try:
                doc.Fields.Update()
                for toc in doc.TablesOfContents:
                    toc.Update()
            except Exception:
                pass
            doc.ExportAsFixedFormat(os.path.abspath(pdf_path), 17, False, 0, 0, 0, 0, 0,
                                    True, True, 0, True, True, False)
            doc.Close(False)
            app.Quit()
            return prog
        except Exception as e:
            last = e
            try:
                app.Quit()
            except Exception:
                pass
    raise RuntimeError("两个引擎都导出失败：%s" % last)


# ---------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(add_help=True)
    ap.add_argument("--doc")
    ap.add_argument("--stamped")
    ap.add_argument("--new-date", required=True)
    ap.add_argument("--old-date")
    ap.add_argument("--pdf")
    ap.add_argument("--list")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--scan-only", action="store_true")
    ap.add_argument("--engine", default="auto", choices=["auto", "word", "wps"])
    a = ap.parse_args()

    new_d = parse_date(a.new_date)

    # --- 盖章件核对模式
    if a.stamped:
        old_d = parse_date(a.old_date) if a.old_date else None
        res, msg = verify_stamped(a.stamped, new_d, old_d)
        print(msg)
        if res:
            for p, why in res["bad"]:
                print("  ❌ PDF p%d：%s" % (p, why))
            if res["unknown"]:
                print("  ⚠️ OCR 不确定页：%s —— 必须目视复核（公章压住日期时会漏识别）"
                      % res["unknown"])
        return 1 if (res and (res["bad"] or res["unknown"])) else 0

    if not a.doc:
        ap.error("需要 --doc（改期）或 --stamped（盖章件核对）")

    # --- 探测旧日期
    if a.old_date:
        old_d = parse_date(a.old_date)
    else:
        from lxml import etree
        z = zipfile.ZipFile(a.doc)
        root = etree.fromstring(z.read("word/document.xml"))
        texts = [para_text(p) for p in root.iter(W + "p")]
        z.close()
        cand = {}
        for t in texts:
            for m in re.finditer(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", t):
                k = (int(m.group(1)), int(m.group(2)), int(m.group(3)))
                if k != new_d:
                    cand[k] = cand.get(k, 0) + 1
        if not cand:
            print("未发现其它落款日期，无需改期。")
            return 0
        old_d = max(cand, key=cand.get)
        print("自动探测旧日期：%d年%d月%d日（%d 处）" % (old_d + (cand[old_d],)))
        for k, v in sorted(cand.items(), key=lambda x: -x[1])[:3]:
            if k != old_d:
                print("  其它候选：%d年%d月%d日（%d 处，如需一并改请显式指定 --old-date）"
                      % (k + (v,)))

    if old_d == new_d:
        print("新旧日期相同，无需处理。")
        return 0

    if a.scan_only:
        from lxml import etree
        z = zipfile.ZipFile(a.doc)
        root = etree.fromstring(z.read("word/document.xml"))
        t = [para_text(p) for p in root.iter(W + "p")]
        z.close()
        print("旧日期 %d 处，新日期 %d 处"
              % (sum(1 for x in t if date_regex(*old_d).search(x)),
                 sum(1 for x in t if date_regex(*new_d).search(x))))
        return 0

    print("== 改期：%d年%d月%d日 → %d年%d月%d日  %s"
          % (old_d + new_d + (("（DRY-RUN，不写文件）" if not a.apply else "（实改）"),)))
    rep, _ = process_docx(a.doc, old_d, new_d, apply=a.apply)
    print("   命中 %d 处，成功改 %d 处" % (rep["total"], rep["ok"]))
    if rep["already_new"]:
        print("   改前已存在新日期 %d 处（可能是上次改过，请确认无混合）" % rep["already_new"])
    for s in rep["samples"]:
        print("   样例：%s" % s)
    if rep["split"]:
        print("   ⚠️ 以下段落无法自动处理，需人工：")
        for i, st, txt, detail in rep["split"]:
            print("      P%d [%s] %r  ← %s" % (i, st, txt, detail))
    if a.apply:
        print("   回读校验：旧日期残留 %d 处；新日期共 %d 处" % (rep["remain_old"], rep["new_count"]))
        print("   备份：%s" % rep.get("backup"))

    if not a.apply:
        print("\n确认无误后加 --apply 执行。")
        return 0

    if rep["remain_old"]:
        return 1

    # --- 出页码清单
    if a.pdf:
        pdfp = a.pdf
        if not os.path.exists(pdfp) or a.apply:
            print("\n== 导出 PDF（刷新域与目录后导出）")
            used = export_pdf(a.doc, pdfp, a.engine)
            print("   引擎：%s → %s" % (used, pdfp))
        rows = build_page_list(pdfp, new_d)
        print("\n== 落款页定位：%d 页" % len(rows))
        for pdfp_i, foot, first in rows:
            print("   PDF P%-4d 页脚%-6s %s" % (pdfp_i, foot if foot else "无", first))
        if a.list:
            note = ("依据 %s（%s 导出）｜共 %d 页 PDF，落款页 %d 页；"
                    "「页脚页码」为打印件页脚数字，与 PDF 页的偏移已逐页实测"
                    % (os.path.basename(a.doc), "本次", len(rows) if False else 0, len(rows)))
            # PDF 总页数
            try:
                import pymupdf
                d = pymupdf.open(pdfp)
                total = d.page_count
                d.close()
            except Exception:
                total = 0
            note = ("依据 %s ｜ PDF 共 %d 页；「页脚页码」= 打印件页脚数字，"
                    "与「PDF页」的偏移已逐页实测，勿自行换算" % (os.path.basename(a.doc), total))
            write_list_xlsx(a.list, rows, note)
            print("\n   清单已写出：%s" % a.list)
    return 0


if __name__ == "__main__":
    sys.exit(main())
