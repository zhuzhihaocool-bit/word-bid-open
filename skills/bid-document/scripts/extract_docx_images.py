# -*- coding: utf-8 -*-
"""
extract_docx_images.py — 从 Word 源按「段落区间 / 关键词章节 / 姓名」提取内嵌图片

存在理由（2026-11 某集团单位报送材料 5 次手写同类代码后固化）：
  历史标书/素材汇编里，"营业执照""备案证明""制度全文""资质证书""排名截图"都是
  内嵌在 docx 里的图（word/media/imageNNN.jpeg），要搬到新文档时手工截图必然失真，
  用 PDF 渲染又是二次压缩。正确做法是直接取 rId → image part 原图。

  但直接取会踩三个坑，本工具默认处理：
    1) 人员登记卡 docx 每人 3 张图，第 2/3 张是**身份证正反面** → 按宽高比剔除；
    2) 证照图有时是**拍照/截取件**（如 1729×1467），上下被裁 → 宽高比告警；
    3) 大文件（169MB/1200 段）先要知道"哪一段挂了几张图" → list_only 模式。

  另两个"静默漏图"的坑（2026-11-13 某国企单位项目实测，都不报错、结果直接是 0）：
    4) **VML 格式**：由 PDF/扫描件转来的 docx 常把图存成 <w:pict><v:imagedata>，
       只有认 <a:blip> 时会漏；本工具两种都收（collect_rids）。
    5) **图片在表格里**：身份证/证书常放 1x2 表，表格不是 w:p 的子元素，
       原实现会整块漏掉；本工具把 w:tbl 也作为条目返回（text 前缀标 [表NxM]）。
  ⇒ 若某节明明有证照但提取数为 0，先看 list_only 的 images 总数与段落文本，
     再确认该 docx 是否 VML 结构（`unzip -p x.docx word/document.xml | grep -c w:pict`）。

用法:
  # 1) 摸结构（段落索引 + 样式 + 图片数 + 文本前缀）
  python extract_docx_images.py --doc 投标文件.docx --list-only

  # 2) 按段落区间取（推荐：先用 list_only 定位）
  python extract_docx_images.py --doc 投标文件.docx --ranges "174-182,905-916" --out src/qlh

  # 3) 按关键词取整节（命中标题→下一个同级标题之间的全部图）
  python extract_docx_images.py --doc 投标文件.docx --keywords "营业执照 探矿权" --out src/kw

  # 4) 保留身份证（默认剔除）
  python extract_docx_images.py --doc 名册.docx --ranges "3-120" --out src/x --keep-horizontal
"""
from __future__ import annotations

import argparse
import io
import json
import os
import re
import sys
from typing import Any

try:
    import docx
    from docx.oxml.ns import qn
    from PIL import Image, ImageDraw
except ImportError as e:  # pragma: no cover
    print(json.dumps({"ok": False, "error": f"缺少依赖: {e}"}, ensure_ascii=False))
    sys.exit(2)


HEADING_STYLE = re.compile(r"^(Heading|标题|heading)\s*\d?", re.I)

# Word 内嵌图有两套完全不同的 XML 表示，必须都认，否则会静默漏图（2026-11-13 实测）：
#   DrawingML：<w:drawing> → <a:blip r:embed="rIdN"/>     ← 新式插图、粘贴图
#   VML     ：<w:pict>    → <v:imagedata r:id="rIdN"/>     ← 老式插图、由 PDF/扫描件转换来的图
# 静默漏图的现场：某土地项目 2026-10-26 标书 92 张扫描页**全部**是 VML，
# 只认 a:blip 时提取结果为 0 张且不报任何错，极易误判"这份文件没有图"。
VML_NS = "urn:schemas-microsoft-com:vml"


def collect_rids(el) -> list[str]:
    """收集一个 XML 元素下所有图片关系 id（DrawingML + VML 双格式，保持文档顺序）"""
    rids: list[str] = []
    for b in el.findall(".//" + qn("a:blip")):
        rid = b.get(qn("r:embed"))
        if rid:
            rids.append(rid)
    for im in el.findall(".//{%s}imagedata" % VML_NS):
        rid = im.get(qn("r:id"))
        if rid:
            rids.append(rid)
    return rids


def _is_heading(style_name: str) -> bool:
    return bool(HEADING_STYLE.match(style_name or ""))


def _heading_level(style_name: str) -> int:
    m = re.search(r"(\d)", style_name or "")
    return int(m.group(1)) if m else 1


def scan_structure(doc) -> list[dict[str, Any]]:
    """遍历 body，返回段落级结构：[{i, style, heading, level, text, imgs:[rid,...]}]

    表格（w:tbl）也作为独立条目返回：证件正反面、证书缩略图常被放在 1x2 / 2x2 表里，
    只遍历 w:p 会把它们整块漏掉。
    """
    items: list[dict[str, Any]] = []
    pi = 0
    for ch in doc.element.body.iterchildren():
        if ch.tag == qn("w:p"):
            from docx.text.paragraph import Paragraph

            p = Paragraph(ch, doc)
            items.append(
                {
                    "i": pi,
                    "style": p.style.name if p.style is not None else "",
                    "heading": _is_heading(p.style.name if p.style is not None else ""),
                    "level": _heading_level(p.style.name if p.style is not None else ""),
                    "text": p.text.strip(),
                    "imgs": collect_rids(ch),
                }
            )
            pi += 1
        elif ch.tag == qn("w:tbl"):
            from docx.table import Table

            try:
                t = Table(ch, doc)
                first = t.rows[0].cells[0].text.strip()[:60] if len(t.rows) else ""
                shape = f"{len(t.rows)}x{len(t.columns)}"
            except Exception:
                first, shape = "", "?"
            items.append(
                {
                    "i": pi,
                    "style": "table",
                    "heading": False,
                    "level": 0,
                    "text": f"[表{shape}] {first}".strip(),
                    "imgs": collect_rids(ch),
                }
            )
            pi += 1
    return items


def parse_ranges(spec: str) -> set[int]:
    out: set[int] = set()
    for part in re.split(r"[,;，；\s]+", spec.strip()):
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out.update(range(int(a), int(b) + 1))
        else:
            out.add(int(part))
    return out


def select_by_keywords(items: list[dict[str, Any]], keywords: list[str]) -> set[int]:
    """命中标题段 → 收集该段到下一个同级或更高级标题之间的所有段落"""
    picked: set[int] = set()
    for idx, it in enumerate(items):
        if not it["heading"]:
            continue
        if not any(k in it["text"] for k in keywords):
            continue
        lvl = it["level"]
        j = idx
        while j < len(items):
            cur = items[j]
            if j > idx and cur["heading"] and cur["level"] <= lvl:
                break
            picked.add(cur["i"])
            j += 1
    return picked


def classify(size: tuple[int, int]) -> str:
    """按宽高比给图分类：portrait(证照竖版) / idcard(身份证类) / photo(裁切件) / other"""
    w, h = size
    if h == 0:
        return "other"
    r = w / h
    if 0.62 <= r <= 0.80:
        return "portrait"          # A4 证照竖版，正常
    if 1.30 <= r <= 1.80 and max(w, h) < 1200:
        return "idcard"            # 身份证正反面
    if 0.90 <= r <= 1.45:
        return "photo"             # 拍照/截取件，可能被裁
    return "other"


def make_contact_sheet(files: list[str], out_path: str, cols: int = 3,
                       thumb: tuple[int, int] = (330, 470)) -> None:
    if not files:
        return
    W, H = thumb
    rows = (len(files) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (W + 10) + 10, rows * (H + 22) + 10), "white")
    dr = ImageDraw.Draw(sheet)
    for k, f in enumerate(files):
        try:
            im = Image.open(f)
        except Exception:
            continue
        im.thumbnail((W, H))
        x = (k % cols) * (W + 10) + 8
        y = (k // cols) * (H + 22) + 18
        sheet.paste(im, (x, y))
        dr.text((x, y - 13), os.path.basename(f), fill="red")
    sheet.save(out_path, quality=85)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--out", default="")
    ap.add_argument("--ranges", default="")
    ap.add_argument("--keywords", default="")
    ap.add_argument("--names", default="")
    ap.add_argument("--list-only", action="store_true")
    ap.add_argument("--keep-horizontal", action="store_true",
                    help="保留身份证类横版图（默认剔除）")
    ap.add_argument("--max-width", type=int, default=1400)
    ap.add_argument("--quality", type=int, default=84)
    ap.add_argument("--contact-sheet", default="")
    ap.add_argument("--prefix", default="", help="输出文件名前缀（如 2023_p）")
    args = ap.parse_args()

    if not os.path.exists(args.doc):
        print(json.dumps({"ok": False, "error": f"文件不存在: {args.doc}"}, ensure_ascii=False))
        return 2

    doc = docx.Document(args.doc)
    items = scan_structure(doc)
    total_img = sum(len(it["imgs"]) for it in items)

    # --- 结构清单模式 ---
    if args.list_only:
        rows = [
            {
                "i": it["i"],
                "style": it["style"],
                "heading": it["heading"],
                "level": it["level"],
                "imgs": len(it["imgs"]),
                "text": it["text"][:70],
            }
            for it in items
            if it["imgs"] or it["heading"] or it["text"]
        ]
        print(json.dumps(
            {"ok": True, "mode": "list_only", "paragraphs": len(items),
             "images": total_img, "rows": rows},
            ensure_ascii=False, indent=1))
        return 0

    # --- 选区 ---
    if args.ranges:
        sel = parse_ranges(args.ranges)
    elif args.keywords:
        sel = select_by_keywords(items, [k for k in re.split(r"[\s,，]+", args.keywords) if k])
    elif args.names:
        sel = set()
        targets = [n for n in re.split(r"[\s,，]+", args.names) if n]
        for idx, it in enumerate(items):
            if it["text"] in targets:
                lvl = it["level"] or 9
                j = idx
                while j < len(items):
                    cur = items[j]
                    if j > idx and cur["heading"] and cur["level"] <= lvl:
                        break
                    sel.add(cur["i"])
                    j += 1
    else:
        sel = {it["i"] for it in items}

    if not sel:
        print(json.dumps({"ok": False, "error": "选区为空（检查 --ranges/--keywords/--names）"},
                         ensure_ascii=False))
        return 1

    if not args.out:
        print(json.dumps({"ok": False, "error": "未指定 --out（不落盘的预览请用 --list-only）"},
                         ensure_ascii=False))
        return 1

    os.makedirs(args.out, exist_ok=True)
    part = doc.part
    saved: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []
    warns: list[str] = []

    for it in items:
        if it["i"] not in sel:
            continue
        for rid in it["imgs"]:
            try:
                blob = part.related_parts[rid].blob
                im = Image.open(io.BytesIO(blob)).convert("RGB")
            except Exception as e:
                skipped.append({"para": it["i"], "rid": rid, "reason": f"读取失败:{e}"})
                continue

            kind = classify(im.size)
            if kind == "idcard" and not args.keep_horizontal:
                skipped.append({"para": it["i"], "size": list(im.size),
                                "reason": "身份证类横版小图（--keep-horizontal 可保留）"})
                continue
            if kind == "photo":
                warns.append(
                    f"段{it['i']} {im.size[0]}x{im.size[1]} 宽高比 {im.width/im.height:.2f} "
                    f"→ 疑似拍照/截取件，证照边框可能被裁，建议改用整页扫描件")

            r = min(args.max_width / im.width, 1.0)
            if r < 1.0:
                im = im.resize((int(im.width * r), int(im.height * r)), Image.LANCZOS)
            fn = f"{args.prefix}{len(saved)+1:02d}.jpg"
            fp = os.path.join(args.out, fn)
            im.save(fp, quality=args.quality, optimize=True)
            saved.append({"file": fp, "para": it["i"], "size": list(im.size),
                          "kind": kind, "kb": round(os.path.getsize(fp) / 1024, 1)})

    sheet = ""
    if args.contact_sheet or args.contact_sheet == "":
        target = args.contact_sheet or os.path.join(".", f"_check_{os.path.basename(args.out)}.jpg")
        try:
            make_contact_sheet([s["file"] for s in saved], target)
            sheet = target
        except Exception:
            sheet = ""

    print(json.dumps({
        "ok": True,
        "doc": args.doc,
        "selected_paragraphs": len(sel),
        "saved": len(saved),
        "skipped": len(skipped),
        "total_images_in_doc": total_img,
        "files": saved,
        "skipped_detail": skipped,
        "warnings": warns,
        "contact_sheet": sheet,
    }, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
