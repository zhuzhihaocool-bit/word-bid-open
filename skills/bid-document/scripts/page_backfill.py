#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
page_backfill.py — 按 PDF 实测页码回填 docx 表格的"页码"列（并复验是否漂移）

为什么需要这个脚本：
  任何一次"加几项业绩 / 补几页资质 / 删一节"，前面所有材料的页码都会整体后移。
  手改数字的后果不是报错，而是**数字还在、只是错的**——评委按页码翻不到，
  证明材料视为未提供。本书 2026-12 一个项目改版 5 轮，页码回填来回做了 4 次，
  每次都是"导出 PDF → 一页页数 → 算页码 → 回填 → 再导一次确认没漂"。

三个必须守住的判据（都是踩过的坑）：
  1. **页码取 PDF 页脚实测值，不要用 "物理页序 − 前置页数" 推算**
     —— 前置部分页数会变（本项目目录从 2 页压到 1 页，硬编码 −2 立刻全体偏 1 页）。
     页脚印的 "— 15 —" 才是评委眼里的页码，直接读它。
  2. **锚点必须跳过封面/目录页**
     —— 目录里同样印着"营业执照"，命中目录页会填成目录的页码。
     判据：前置页没有页脚页码，正文页才有，所以"只在前置页之后的页里找锚点"。
  3. **回填后必须复验**
     —— 填完再导一次 PDF（或对同版 PDF 重跑 verify），逐行比对"表内值 == 实测值"。
     填表本身可能改变分页（单元格内容变长→换行），不复验等于没做。

用法：
  # 1) 先刷新域并导出 PDF（页码以这份为准）
  #    word-bid: refresh_fields  /  convert_pdf
  # 2) 预演：看每行将命中哪一页，不写盘
  python page_backfill.py --docx 标书.docx --pdf 标书.pdf --config pages.json --dry-run
  # 3) 实填
  python page_backfill.py --docx 标书.docx --pdf 标书.pdf --config pages.json
  # 4) 复验（重新导出 PDF 后再跑，确认零漂移）
  python page_backfill.py --docx 标书.docx --pdf 标书.pdf --config pages.json --mode verify

config JSON：
  {
    "footer_pattern": "—\\s*(\\d+)\\s*—",     // 可选，默认匹配 "— 15 —"
    "anchor_len": 10,                          // 可选，锚点取前 N 字（默认 10）
    "tables": [
      {
        "header_contains": "材料名称",         // 表头行含此串 → 认定是这张表
        "anchor_col": 1,                       // 锚点取自该列（0 基），即"材料名称"列
        "page_col": 4,                         // 页码写进该列；省略则取最后一列
        "skip_anchor": "合计",                 // 可选，锚点含此串的行跳过（合计行）
        "prefix_strip": "^(\\d+[、.．]\\s*)",   // 可选，去掉锚点里的"1、"序号再搜
        "anchors": ["营业执照", "…"]           // 可选：给了就按此顺序覆盖，不再从表里取
      }
    ]
  }

  说明：anchors 优先；不给则自动从 anchor_col 读每行文字（推荐，少维护一份清单）。

退出码：0 全部命中且（verify 时）一致 / 1 有未命中行或非致命警告 / 2 参数错误或 verify 发现不一致
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from typing import Any

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
DEFAULT_FOOTER = r"—\s*(\d+)\s*—"


def qn(tag: str) -> str:
    return "{%s}%s" % (W_NS, tag.split(":", 1)[1])


# ---------------------------------------------------------------- PDF 侧
def load_pages(pdf: str) -> list[dict]:
    """逐页取文本与页脚实测页码。前置页（封面/目录）没有页脚页码，printed=None。"""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz  # 旧版
    doc = fitz.open(pdf)
    out = []
    for i, page in enumerate(doc):
        text = page.get_text()
        flat = re.sub(r"\s+", "", text)
        out.append({"index": i + 1, "text": flat, "raw": text, "printed": None})
    doc.close()
    return out


def assign_printed(pages: list[dict], pattern: str) -> None:
    """从每页末尾一段文本里抠页脚页码。"""
    rx = re.compile(pattern)
    for p in pages:
        # 页脚通常在页面最后几行，取末尾 120 字符足够
        tail = p["raw"][-160:] if len(p["raw"]) > 160 else p["raw"]
        m = rx.search(tail)
        if m:
            try:
                p["printed"] = int(m.group(1))
            except (ValueError, IndexError):
                p["printed"] = None


def first_body_page(pages: list[dict]) -> int:
    """正文起始页（1 基物理序）：第一个带页脚页码的页。"""
    for p in pages:
        if p["printed"] is not None:
            return p["index"]
    return 1


def is_front_matter(page: dict) -> bool:
    """前置页（封面/目录/说明）判定：有"目录"或大量 ............ 引导点。"""
    t = page["text"]
    if "目录" in t[:200]:
        return True
    if t.count("..") >= 5 or t.count("…") >= 10:
        return True
    return False


def _probe_variants(anchor: str, min_len: int) -> list[str]:
    """由锚点生成搜索用的候选词，从严格到宽松。

    表内文字与正文标题经常不同形，所以候选词要覆盖三种变形：
      "营业执照（副本复印件）"   → 正文标题只写 "营业执照"
      "土地估价机构备案函"       → 正文标题写 "土地估价机构备案证明"
      "拟处置资产所涉及其持有的三套住宅…" → 正文标题挂着"1、"序号

    规则（顺序即优先级）：
      1. 原文（去括号与标点）
      2. 括号前的主体词 —— **不受 min_len 约束**，只要求 ≥3 字
         （"营业执照"只有 4 字，若按 min_len=8 筛掉就永远搜不到，
          这是本书 2026-12 实测踩到的坑）
      3. 主体词逐级缩短，每次减 1 字，一直试到 3 字
    """
    raw = re.sub(r"\s+", "", anchor or "")
    raw = re.sub(r"^\d+[、.．]\s*", "", raw)
    if not raw:
        return []

    def scrub(x: str) -> str:
        """只去掉**句读类**标点，保留证/书/函/证等实义字。

        千万别把"证"也当标点洗掉 —— 曾用 [（）()【】：，。、；] 一并删，
        结果"会员证书"洗成"会员书"、"备案证明"洗成"备案明"，
        候选词全部错位，后缀匹配失效（本书 2026-12 实测）。
        """
        return re.sub(r"[（）()【】\[\]：:，,。.、；;\s]", "", x)

    out: list[str] = []
    raw_s = scrub(raw)
    if len(raw_s) >= 2:
        out.append(raw_s)

    _r = scrub(raw)
    _r = re.sub(r"[（(][^（()）]*[）)]$", "", _r)   # 只剥"末尾的括注"
    main = _r
    if len(main) >= 2 and main not in out:
        out.append(main)

    base = main if len(main) >= 2 else raw_s
    for n in range(len(base) - 1, 1, -1):   # 每次减 1，别一次减 2（会跳过正解长度）
        p_ = base[:n]
        if p_ not in out:
            out.append(p_)
    return out


def locate(pages: list[dict], anchor: str, body_start: int,
           min_len: int = 6, exclude: tuple[str, ...] = (),
           skip_pages: set[int] | None = None,
           aliases: dict[str, str] | None = None,
           last_page: bool = False) -> tuple[int | None, str]:
    """在正文页里找锚点，返回 (命中页物理序, 实际用的候选词)。

    三道防线（都是踩过的坑）：
      1. 只在前置页之后找 —— 前置页没有页脚页码
      2. 排除目录页/引导点满屏的页 —— 目录里同样印着"营业执照"
      3. 排除列举型汇总页 —— 表格自身所在页把一堆材料名并列，靠 exclude 词表剔除
    另有 skip_pages：同名多行（业绩表里三条"拟转让房地产评估项目"仅编号不同）
    命中同一页时，后来的行跳过已用页继续往后找。
    """
    skip_pages = skip_pages or set()
    _hits: list[int] = []
    # 别名优先：表内写的名称与正文标题不同名时（"资产评估资格证书" vs
    # "资产评估机构备案证明"），靠 config 里的 aliases 显式指路
    seq: list[str] = []
    if aliases:
        key = re.sub(r"\s+", "", anchor or "")
        for k, v in aliases.items():
            if k and k in key:
                seq.extend(_probe_variants(v, 3))
    seq.extend(_probe_variants(anchor, min_len))
    for probe in seq:
        _hits.clear()
        for p in pages:
            if p["index"] < body_start:
                continue
            if p["index"] in skip_pages:
                continue
            if is_front_matter(p):
                continue
            if exclude and any(x and x in p["text"] for x in exclude):
                continue
            need = [w for w in probe.split("|") if w]
            if need and all(w in p["text"] for w in need):
                return p["index"], probe
    return None, ""


# ---------------------------------------------------------------- docx 侧
def iter_tables(doc):
    return list(doc.tables)


def header_text(table) -> str:
    if not table.rows:
        return ""
    try:
        return re.sub(r"\s+", "", "".join(c.text for c in table.rows[0].cells))
    except Exception:
        return ""


def find_table(doc, hint: str):
    h = re.sub(r"\s+", "", hint)
    for t in iter_tables(doc):
        if h and h in header_text(t):
            return t
    return None


def read_cell(cell) -> str:
    return re.sub(r"\s+", " ", cell.text).strip()


def write_cell(cell, value: str, size_pt: float = 9.5) -> None:
    """写入单元格：保留首个段落与其格式，只换文字；多余段落清掉。"""
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn as dqn

    paras = cell.paragraphs
    first = paras[0]
    for extra in paras[1:]:
        extra._element.getparent().remove(extra._element)
    for r in list(first.runs):
        r._element.getparent().remove(r._element)
    first.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = first.paragraph_format
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(1)
    pf.space_after = Pt(1)
    run = first.add_run(str(value))
    run.font.name = "宋体"
    run.font.size = Pt(size_pt)
    run._element.rPr.rFonts.set(dqn("w:eastAsia"), "宋体")


def row_anchor(row, col: int, strip: str | None) -> str:
    try:
        cells = row.cells
    except Exception:
        return ""
    if col >= len(cells):
        return ""
    txt = read_cell(cells[col])
    if strip:
        txt = re.sub(strip, "", txt, count=1)
    return txt


# ---------------------------------------------------------------- 主流程
def run(args) -> dict:
    from docx import Document

    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    footer_pat = cfg.get("footer_pattern") or DEFAULT_FOOTER
    anchor_len = int(cfg.get("anchor_len") or 0)   # 0=用整段单元格文字，别随意截断
    tables_cfg = cfg.get("tables") or []
    if not tables_cfg:
        return {"exit_code": 2, "stdout": "config 里没有 tables", "stderr": ""}

    pdf = args.pdf
    if not pdf or pdf.lower() == "auto":
        stem = os.path.splitext(args.docx)[0]
        pdf = stem + ".pdf"
    if not os.path.exists(pdf):
        return {"exit_code": 2, "stdout": "",
                "stderr": "找不到 PDF：%s（先刷新域导出 PDF，页码以这份为准）" % pdf}

    # 全局排除词：所有表的表头特征 —— 汇总表页会把一堆材料名/人名并列，
    # 不排除就会把"清单页"当成"材料本身那一页"（本书 2026-12 实测）。
    global_exclude: set[str] = set()
    for _tc in tables_cfg:
        for _k in ("header_contains",):
            if _tc.get(_k):
                global_exclude.add(str(_tc[_k]))
        for _x in (_tc.get("exclude") or []):
            global_exclude.add(str(_x))

    pages = load_pages(pdf)
    assign_printed(pages, footer_pat)
    body_start = first_body_page(pages)
    numbered = sum(1 for p in pages if p["printed"] is not None)

    doc = Document(args.docx)
    lines: list[str] = []
    lines.append("=== 页码回填 %s ===" % os.path.basename(args.docx))
    lines.append("PDF：%s  共 %d 页，带页脚页码 %d 页，正文起于物理第 %d 页"
                 % (os.path.basename(pdf), len(pages), numbered, body_start))
    if numbered == 0:
        lines.append("[WARN] 整份 PDF 没读到页脚页码，锚点将无法换算成正文页码。"
                     "请确认 PDF 是由本 docx 导出、且页脚有不含域结果的数字。")

    report: dict[str, Any] = {"pdf": pdf, "pages": len(pages),
                              "body_start": body_start, "tables": []}
    miss_total = 0
    diff_total = 0

    for tc in tables_cfg:
        hint = tc.get("header_contains") or ""
        anchor_col = int(tc.get("anchor_col", 1))
        page_col = tc.get("page_col")
        strip = tc.get("prefix_strip")
        skip_anchor = tc.get("skip_anchor")
        anchors_cfg = tc.get("anchors")
        anchor_tpl = tc.get("anchor_template")      # 如 "{}（"：把人名补成"李四（"
        exclude = tuple(global_exclude | set(tc.get("exclude") or ()))
        require_all = bool(tc.get("require_all"))     # True=锚点词须全部出现（人名场景）
        min_al = int(tc.get("min_anchor_len") or (4 if require_all else 6))
        start_after = tc.get("start_after")            # 只在该标题所在页之后找
        pages_override = tc.get("pages") or []         # 纯图片页无文字层时直接给定
        anchor_extra = tc.get("anchor_extra") or ""    # 追加限定词，让锚点更具体
        last_page = bool(tc.get("last_page"))          # True=取最后命中页（组末页/末尾汇总页）

        table = find_table(doc, hint)
        if table is None:
            lines.append("[FAIL] 未找到表头含「%s」的表" % hint)
            report["tables"].append({"hint": hint, "status": "TABLE_NOT_FOUND"})
            miss_total += 1
            continue

        ncol = len(table.columns)
        pcol = int(page_col) if page_col is not None else ncol - 1
        if pcol >= ncol:
            lines.append("[FAIL] 表「%s」页码列索引 %d 超出列数 %d" % (hint, pcol, ncol))
            miss_total += 1
            continue

        search_from = body_start
        if start_after:
            h, _ = locate(pages, start_after, body_start, min_len=6)
            if h:
                search_from = h

        data_rows = table.rows[1:]
        # 合计行（锚点第一列常留空、第二列写"合计"）一律排除
        if skip_anchor:
            data_rows = [r for r in data_rows
                         if skip_anchor not in row_anchor(r, 1, None)]
        data_rows = [r for r in data_rows
                     if row_anchor(r, anchor_col, strip).strip()]

        lines.append("")
        lines.append("—— 表：%s（%d 行待填，页码列 #%d）" % (hint, len(data_rows), pcol))
        t_rows = []
        used_pages: set[int] = set()
        for i, row in enumerate(data_rows):
            if anchors_cfg and i < len(anchors_cfg):
                anchor = anchors_cfg[i]
            else:
                anchor = row_anchor(row, anchor_col, strip)
            anchor_short = re.sub(r"\s+", "", anchor)
            if anchor_len > 0:
                anchor_short = anchor_short[:anchor_len]

            probe = anchor_short
            if anchor_extra:
                probe = anchor_extra.replace("{}", anchor_short)
            if anchor_tpl:
                probe = anchor_tpl.replace("{}", re.sub(r"\s+", "", anchor))
            _ov = pages_override[i] if (pages_override and i < len(pages_override)) else None
            if _ov not in (None, "", 0, "0"):
                pdf_idx = int(_ov)          # 人工指定物理页序（0/空=不指定）
            else:
                pdf_idx, used = locate(pages, probe, search_from,
                                       min_len=min_al, exclude=exclude,
                                       skip_pages=used_pages, last_page=last_page)
            if pdf_idx is not None:
                used_pages.add(pdf_idx)
            printed = None
            if pdf_idx is not None:
                printed = pages[pdf_idx - 1]["printed"]
                if printed is None:  # 命中页没有页码（不该发生，兜底）
                    printed = pdf_idx - (body_start - 1)

            cell = row.cells[pcol]
            before = read_cell(cell)
            status = "MISS"
            if printed is not None:
                want = str(printed)
                if args.mode == "verify":
                    status = "OK" if before == want else "DIFF"
                    if status == "DIFF":
                        diff_total += 1
                else:
                    status = "OK"
                    if not args.dry_run and before != want:
                        write_cell(cell, want)
                after = want
            else:
                if before in ("—", "-", "－", "无", "/", ""):
                    status = "N/A"          # 本来就没有这份材料，不算未命中
                else:
                    miss_total += 1
                after = before

            shown = anchor_short if len(anchor_short) <= 16 else anchor_short[:15] + "…"
            lines.append("  %2d. %-34s → 正文页 %-4s [%s]%s"
                         % (i + 1, shown,
                            after if after else "—", status,
                            "" if before in ("", after) else "  原值=%s" % before))
            t_rows.append({"row": i + 1, "anchor": anchor_short,
                           "page": after, "before": before, "status": status})

        report["tables"].append({"hint": hint, "status": "OK", "rows": t_rows})

    if args.dry_run:
        lines.append("")
        lines.append("[DRY-RUN] 未写盘。确认无误后去掉 --dry-run 实填。")
    elif args.mode != "verify":
        doc.save(args.docx)
        lines.append("")
        lines.append("已写回：%s" % args.docx)
        lines.append("下一步：重新导出 PDF（刷新域），再以 --mode verify 跑一次确认零漂移。")

    if args.mode == "verify":
        lines.append("")
        if diff_total:
            lines.append("[FAIL] %d 行页码与 PDF 实测不一致 —— 分页已变，重新回填" % diff_total)
        elif miss_total:
            lines.append("[WARN] %d 项未命中锚点，需人工指定 anchors" % miss_total)
        else:
            lines.append("[PASS] 全部页码与 PDF 实测一致")

    exit_code = 2 if (args.mode == "verify" and diff_total) else (1 if miss_total else 0)
    report["exit_code"] = exit_code
    report["miss"] = miss_total
    report["diff"] = diff_total
    return {"exit_code": exit_code, "stdout": "\n".join(lines),
            "stderr": "", "report": report}


def main() -> int:
    ap = argparse.ArgumentParser(description="按 PDF 实测页码回填 docx 表格页码列")
    ap.add_argument("--docx", required=True, help="目标 docx（就地改）")
    ap.add_argument("--pdf", default="auto", help="同版 PDF；auto=同目录同名 .pdf")
    ap.add_argument("--config", required=True, help="表格与锚点配置 JSON")
    ap.add_argument("--mode", default="fill", choices=["fill", "verify"],
                    help="fill=回填 / verify=只比对不回写")
    ap.add_argument("--dry-run", action="store_true", help="只预演不写盘")
    args = ap.parse_args()

    res = run(args)
    if res["stdout"]:
        print(res["stdout"])
    if res["stderr"]:
        print(res["stderr"], file=sys.stderr)
    if res.get("report"):
        print("REPORT_JSON: " + json.dumps(res["report"], ensure_ascii=False))
    return res["exit_code"]


if __name__ == "__main__":
    raise SystemExit(main())
