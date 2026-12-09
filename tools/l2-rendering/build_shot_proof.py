#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""build_shot_proof.py — 把一批企业信息截图组装成「证明册」PDF（A4 横版，一页一图）

背景
----
招标文件对"大型国企业绩"要求：注册资本金 5000 万及以上 + 甲方为国有企业，
需提供甲方营业执照或官网截图 + 天眼查/企查查等平台体现单位性质的查询截图。
实务做法是逐家截图后装订成册交评委。手工排版费时且容易糊，本脚本一键出册。

用法
----
1) 最简（无结构化数据，封面只列文件名清单）：
   python build_shot_proof.py --dir 截图目录 --out 证明册.pdf \
          --title "大型国企业绩" --subtitle "甲方国有企业性质及注册资本证明"

2) 带结构化汇总表（推荐）：准备 meta.json 后用 --meta 传入
   [
     {"file": "01_某某公司.jpg", "name": "某某公司", "cap": "1,186,371.913695",
      "tag": "国有企业", "extra": "01b_某某公司_股东信息.jpg"},
     ...
   ]
   - cap  注册资本（万元，纯数字或原文，脚本不去单位）
   - tag  性质标识，**必须照抄截图原文**（国有企业/省管国企/央企子公司/县（区）管国企）
   - extra 可选：该主体另附的补充页截图（如股东信息页），单独成页排在主图之后

3) 先看排版（不落盘）：
   python build_shot_proof.py --dir ... --out ... --dry-run

要点（踩过的坑）
----
- 截图统一 1600×1100 视口、页面顶部对齐（企业名+标签+注册资本须同屏）
- 浏览器右侧扩展侧栏约 60px，用 --trim-right 60 裁掉，否则右侧一条无意义竖条
- 单页放图时高度上限要留出标题/说明行，否则 reportlab 会自动分页产生空白页
- 性质标识严禁自行拔高：截图写"央企子公司"就不能写"央企"

依赖：reportlab、pymupdf、Pillow（venv default 已装）
退出码：0 正常；2 参数错误；3 目录内无可用图片。
"""
import argparse
import json
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8")


def natural_key(s):
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", s)]


def collect_images(folder, pattern):
    exts = tuple(e.strip().lower() for e in pattern.split(",") if e.strip())
    files = []
    for fn in os.listdir(folder):
        low = fn.lower()
        if not low.endswith(exts):
            continue
        if fn.startswith(("_", ".")) or fn.startswith("~$"):
            continue
        files.append(os.path.join(folder, fn))
    files.sort(key=lambda p: natural_key(os.path.basename(p)))
    return files


def trim_image(src, dst, trim_right):
    from PIL import Image
    im = Image.open(src).convert("RGB")
    w, h = im.size
    # 保护：宽度 ≤1550 通常说明已经裁过（1600 原图裁 60px → 1540），不再重复裁
    if trim_right and w > 1550:
        im = im.crop((0, 0, w - trim_right, h))
    im.save(dst, quality=92)
    return dst


def build(title, subtitle, images, out, meta_map, trim_right, footer, page_size_landscape,
          dry_run):
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import (BaseDocTemplate, Frame, Image as RLImage, NextPageTemplate,
                                    PageBreak, PageTemplate, Paragraph, Spacer, Table, TableStyle)
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from PIL import Image as PILImage

    # 字体：优先 simhei（标题）/ simsun（正文），缺失时退回系统默认
    cn, cnb = "Helvetica", "Helvetica-Bold"
    for path, alias in (("C:/Windows/Fonts/simsun.ttc", "CN"), ("C:/Windows/Fonts/simhei.ttf", "CNB")):
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont(alias, path))
                if alias == "CN":
                    cn = "CN"
                else:
                    cnb = "CNB"
            except Exception:
                pass

    TITLE = ParagraphStyle("t", fontName=cnb, fontSize=16, leading=26, spaceAfter=8, alignment=1)
    SUB = ParagraphStyle("c", fontName=cn, fontSize=10.5, leading=16, alignment=1)
    H = ParagraphStyle("h", fontName=cnb, fontSize=11.5, leading=19, spaceBefore=2, spaceAfter=4,
                       textColor=colors.HexColor("#12395e"))
    B = ParagraphStyle("b", fontName=cn, fontSize=9, leading=14)
    SM = ParagraphStyle("s", fontName=cn, fontSize=7.6, leading=11.5, textColor=colors.HexColor("#555555"))

    PW, PH = landscape(A4) if page_size_landscape else A4
    MAXW, MAXH = PW - 28 * mm, PH - 62 * mm

    def foot(canvas, doc):
        canvas.setFont(cn, 7.5)
        canvas.setFillColor(colors.HexColor("#666666"))
        canvas.drawString(14 * mm, 8 * mm, footer[:120])
        canvas.drawRightString(PW - 14 * mm, 8 * mm, "第 %d 页" % doc.page)

    story = [NextPageTemplate("cover")]
    story.append(Spacer(1, 6 * mm))
    if title:
        story.append(Paragraph(title, TITLE))
    if subtitle:
        story.append(Paragraph(subtitle, TITLE))
    story.append(Spacer(1, 3 * mm))
    story.append(Paragraph("（企业信息查询平台截图）", SUB))
    story.append(Spacer(1, 6 * mm))

    if meta_map:
        rows = [["序号", "主体名称", "注册资本（万元）", "性质标识（截图原文）"]]
        for i, fp in enumerate(images, 1):
            m = meta_map.get(os.path.basename(fp)) or {}
            rows.append([str(i), m.get("name") or os.path.basename(fp).rsplit(".", 1)[0],
                         str(m.get("cap", "")), str(m.get("tag", ""))])
        t = Table(rows, colWidths=[11 * mm, 62 * mm, 34 * mm, 54 * mm])
        t.setStyle(TableStyle([
            ("FONTNAME", (0, 0), (-1, -1), cn), ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e4eef8")),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#9fb6cc")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (0, -1), "CENTER"), ("ALIGN", (2, 0), (2, -1), "CENTER"),
            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(t)
        story.append(Spacer(1, 4 * mm))

    story.append(Paragraph(
        "说明：本册所附截图取自企业信息查询平台，截图中显示主体名称、统一社会信用代码、"
        "法定代表人、注册资本及对应性质标识。性质标识一栏照抄截图原文，未作任何加工或拔高。", SM))
    story.append(NextPageTemplate("shot"))
    story.append(PageBreak())

    cropped_dir = os.path.join(os.path.dirname(os.path.abspath(out)), "_shot_proof_tmp")
    if not dry_run:
        os.makedirs(cropped_dir, exist_ok=True)

    # 统计总页数预估（主图 + extra）
    for i, fp in enumerate(images, 1):
        m = meta_map.get(os.path.basename(fp)) or {}
        nm = m.get("name") or os.path.basename(fp).rsplit(".", 1)[0]
        cap = str(m.get("cap", ""))
        tag = str(m.get("tag", ""))
        story.append(Paragraph("%d. %s" % (i, nm), H))
        if cap or tag:
            story.append(Paragraph("注册资本：<b>%s</b>　｜　性质标识：<b>%s</b>" % (cap or "—", tag or "—"), B))
        story.append(Spacer(1, 2 * mm))

        target = fp
        if trim_right and not dry_run:
            target = os.path.join(cropped_dir, os.path.basename(fp))
            trim_image(fp, target, trim_right)
        elif trim_right and dry_run:
            from PIL import Image
            iw, ih = Image.open(fp).size
            print("  [dry] %s 将裁右侧 %dpx（原宽 %d）" % (os.path.basename(fp), trim_right, iw))

        iw, ih = PILImage.open(target).size
        ratio = min(MAXW / iw, MAXH / ih)
        story.append(RLImage(target, width=iw * ratio, height=ih * ratio))

        extra = m.get("extra")
        if extra:
            ex_path = os.path.join(os.path.dirname(fp), extra)
            if os.path.exists(ex_path):
                story.append(PageBreak())
                story.append(Paragraph("%d-附. %s（补充证明）" % (i, nm), H))
                story.append(Spacer(1, 2 * mm))
                ex_target = ex_path
                if trim_right and not dry_run:
                    ex_target = os.path.join(cropped_dir, extra)
                    trim_image(ex_path, ex_target, trim_right)
                ew, eh = PILImage.open(ex_target).size
                r2 = min(MAXW / ew, MAXH / eh)
                story.append(RLImage(ex_target, width=ew * r2, height=eh * r2))

        if i < len(images):
            story.append(PageBreak())

    if dry_run:
        print("\n[dry-run] 共 %d 张截图，预计 %d 页（含封面%s）"
              % (len(images), len(images) + 1 + sum(1 for f in images
                 if (meta_map.get(os.path.basename(f)) or {}).get("extra")),
                 "与汇总表" if meta_map else ""))
        return

    port_w = PH - 30 * mm
    doc = BaseDocTemplate(out, pagesize=PW > PH and landscape(A4) or A4,
                          leftMargin=14 * mm, rightMargin=14 * mm,
                          topMargin=12 * mm, bottomMargin=14 * mm)
    land = Frame(14 * mm, 14 * mm, PW - 28 * mm, PH - 26 * mm, id="land")
    port = Frame((PW - port_w) / 2, 14 * mm, port_w, PH - 26 * mm, id="port")
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=[port], pagesize=PW > PH and landscape(A4) or A4, onPage=foot),
        PageTemplate(id="shot", frames=[land], pagesize=PW > PH and landscape(A4) or A4, onPage=foot),
    ])
    doc.build(story)
    print("生成: %s" % out)
    try:
        import pymupdf
        d = pymupdf.open(out)
        print("页数: %d | 大小: %.2f MB" % (len(d), os.path.getsize(out) / 1048576))
        d.close()
    except Exception:
        pass


def main():
    ap = argparse.ArgumentParser(description="截图组装证明册 PDF（A4横版一页一图）")
    ap.add_argument("--dir", required=True, help="截图目录")
    ap.add_argument("--out", required=True, help="输出 PDF 路径")
    ap.add_argument("--title", default="", help="封面主标题")
    ap.add_argument("--subtitle", default="", help="封面副标题")
    ap.add_argument("--meta", default="", help="meta.json（file/name/cap/tag/extra）")
    ap.add_argument("--pattern", default=".jpg,.jpeg,.png", help="图片扩展名，逗号分隔")
    ap.add_argument("--trim-right", type=int, default=0, help="裁掉右侧像素（浏览器侧栏约60）")
    ap.add_argument("--portrait", action="store_true", help="竖版 A4（默认横版）")
    ap.add_argument("--footer", default="", help="页脚文字")
    ap.add_argument("--dry-run", action="store_true", help="只打印排版预估，不落盘")
    args = ap.parse_args()

    if not os.path.isdir(args.dir):
        print("ERROR: --dir 不存在: %s" % args.dir)
        return 2
    images = collect_images(args.dir, args.pattern)
    if not images:
        print("ERROR: 目录内没有匹配的图片（pattern=%s）" % args.pattern)
        return 3

    meta_map = {}
    if args.meta:
        try:
            with open(args.meta, encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                meta_map = {os.path.basename(str(x.get("file", ""))): x for x in data if x.get("file")}
            elif isinstance(data, dict):
                meta_map = {os.path.basename(k): v for k, v in data.items()}
        except Exception as exc:
            print("ERROR: --meta 解析失败: %s" % exc)
            return 2

    print("截图 %d 张，meta %d 条" % (len(images), len(meta_map)))

    # 剔除被 meta 引用为 extra（补充页）的图片，避免同一张图既独立成页又当补充页
    extras = {os.path.basename(str(v.get("extra", "")))
              for v in meta_map.values() if v.get("extra")}
    if extras:
        before = len(images)
        images = [p for p in images if os.path.basename(p) not in extras]
        if before != len(images):
            print("已剔除 %d 张作为补充页的截图（避免重复收录）" % (before - len(images)))

    build(args.title, args.subtitle, images, args.out, meta_map,
          args.trim_right, args.footer, not args.portrait, args.dry_run)
    return 0


if __name__ == "__main__":
    sys.exit(main())
