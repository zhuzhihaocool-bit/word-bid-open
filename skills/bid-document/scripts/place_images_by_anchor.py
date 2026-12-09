# -*- coding: utf-8 -*-
"""
place_images_by_anchor.py — 按锚点文本把一批图片逐张插入 docx（一图一页），并做页数自校验

存在理由（2026-11-13 某国企单位项目固化）：
  资质件入册时，"一个占位符要塞几十张扫描页"是常态（本项目 6 处占位、103 张图、
  审计报告一家 28 页）。手工拖图会漏页、错序、撑破版面；而 insert_images 走 edsdk
  需要编辑器打开文件，上百张图会非常慢且中途易断。本工具纯 python-docx 改文件，
  一次进程完成全部插图。

与 insert_images.py 的分工：
  - insert_images：少量图、需要精确定位到"某锚点第 N 次出现"、走 editorsdk 实时可见
  - 本工具：**成批**（几十上百张）、**一图一页**、只改文件不依赖编辑器、带页数自校验

四个必须遵守的排版约束（全部踩过坑）：
  1) 图片段落一律 `first_line_indent=0` + `left_indent=0` + `space_before/after=0`
     —— 否则继承正文首行缩进，扫描件会被推右、右侧被裁；
  2) 宽度默认取 **section 版心宽**（不是硬编码 14.66cm），高度超 `--max-height` 时
     按高反算宽 —— 竖向扫描件（宽高比≈0.71）铺满宽后高约 20.7cm 正好一页，
     横版证书（比≈1.5）铺满宽后只有 9.8cm，下方留白属正常，不要强行拉伸；
  3) 段落必须先 `doc.add_paragraph()` 创建、设好格式、再 `anchor.addnext()` 移位
     —— 直接构造 w:p 元素容易漏 rPr/命名空间；
  4) 删锚点段要**先插图后删段**：图是插在锚点段之后的，先删段会让 addnext 失去参照。

页数自校验（本项目实测规律）：
  不产生额外分页时，**新页数 ≈ 原页数 + 插图张数**。换算不符就是有图被挤进同页
  （宽度/高度没设对）或有图溢出到下一页留下半页空白。用 convert_pdf / refresh_fields
  导 PDF 后 `ComputeStatistics(2)` 数页数比对即可。

用法:
  # 1) 先看结构，确认锚点文本唯一（list_only 口径同 extract_docx_images）
  python place_images_by_anchor.py --doc 模板.docx --spec spec.json --dry-run

  # 2) 实插
  python place_images_by_anchor.py --doc 模板.docx --spec spec.json --out 已填.docx

spec.json:
{
  "max_height_cm": 23,
  "jobs": [
    {"anchor": "（此处插入营业执照副本复印件", "match": "startswith",
     "drop_anchor": true, "position": "after",
     "images": ["src/1执照/01_营业执照.png", "src/1执照/02_登记信息.png"]},
    {"anchor": "1、《证券期货相关业务评估资格证书》", "match": "startswith",
     "drop_anchor": false, "position": "after",
     "images": ["src/6其他/02_p1.jpg"]}
  ]
}

  match: startswith(默认) | contains | exact
  position: after(默认) | before
  drop_anchor: 是否删除锚点段（"（此处插入…）"这类占位符传 true；正式条目标题传 false）

退出码: 0=全部命中；1=有锚点缺失；2=参数/依赖错误
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
from typing import Any

try:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm
    from PIL import Image
except ImportError as e:  # pragma: no cover
    print(json.dumps({"ok": False, "error": f"缺少依赖: {e}"}, ensure_ascii=False))
    sys.exit(2)


def body_width_cm(doc) -> float:
    """读第一节版心宽度（cm）。取最小节，避免多节文档里横版节把宽度带偏。"""
    widths = []
    for sec in doc.sections:
        try:
            w = (sec.page_width - sec.left_margin - sec.right_margin) / 360000.0
            if w > 1:
                widths.append(w)
        except Exception:
            continue
    return min(widths) if widths else 14.6


def fit_size(path: str, box_w: float, max_h: float) -> tuple[float, float]:
    with Image.open(path) as im:
        w, h = im.size
    if not w or not h:
        return box_w, box_w
    wc = box_w
    hc = box_w * h / w
    if hc > max_h:
        hc = max_h
        wc = max_h * w / h
    return round(wc, 2), round(hc, 2)


def make_pic_para(doc, img: str, wc: float):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.space_before = Cm(0)
    pf.space_after = Cm(0)
    pf.line_spacing = 1.0
    p.add_run().add_picture(img, width=Cm(wc))
    return p


def find_anchor(doc, text: str, mode: str):
    for idx, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if not t:
            continue
        if mode == "exact" and t == text:
            return idx, p
        if mode == "contains" and text in t:
            return idx, p
        if mode == "startswith" and t.startswith(text):
            return idx, p
    return -1, None


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--spec", required=True)
    ap.add_argument("--out", default="")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    if not os.path.exists(args.doc):
        print(json.dumps({"ok": False, "error": f"文件不存在: {args.doc}"}, ensure_ascii=False))
        return 2
    if not os.path.exists(args.spec):
        print(json.dumps({"ok": False, "error": f"spec 不存在: {args.spec}"}, ensure_ascii=False))
        return 2

    with open(args.spec, encoding="utf-8") as f:
        spec = json.load(f)
    jobs = spec.get("jobs") or []
    if not jobs:
        print(json.dumps({"ok": False, "error": "spec.jobs 为空"}, ensure_ascii=False))
        return 2

    doc = docx.Document(args.doc)
    box_w = spec.get("page_width_cm") or body_width_cm(doc)
    max_h = float(spec.get("max_height_cm") or 23.0)

    def locate(job):
        return find_anchor(doc, job.get("anchor", ""), job.get("match", "startswith"))

    def insert_job(job, entry):
        """在锚点后逐张插图（一图一页），最后按需删锚点段"""
        idx, para = locate(job)
        if para is None:
            entry["status"] = "锚点未命中"
            return False
        imgs = [p for p in (job.get("images") or []) if os.path.exists(p)]
        if not imgs:
            entry["status"] = "无可用图片"
            return False
        anchor_el = para._p
        cur = anchor_el
        for img in imgs:
            wc, _hc = fit_size(img, box_w, max_h)
            p = make_pic_para(doc, img, wc)
            el = p._p
            el.getparent().remove(el)   # 从文档尾部摘下，再挪到目标位
            cur.addnext(el)
            cur = el
        if job.get("drop_anchor"):
            anchor_el.getparent().remove(anchor_el)
        entry["status"] = "已插入"
        return True

    # ---------- dry-run：只演算，不落盘 ----------
    if args.dry_run:
        plan, missing = [], 0
        for job in jobs:
            idx, para = locate(job)
            imgs = [p for p in (job.get("images") or []) if os.path.exists(p)]
            lost = [p for p in (job.get("images") or []) if not os.path.exists(p)]
            entry = {
                "anchor": job.get("anchor", "")[:40],
                "para_index": idx,
                "matched": para is not None,
                "images_found": len(imgs),
                "images_missing": lost,
                "drop_anchor": bool(job.get("drop_anchor")),
                "status": "待插入" if (para is not None and imgs) else "未就绪",
                "sizes": [fit_size(p, box_w, max_h) for p in imgs],
            }
            if para is None or not imgs:
                missing += 1
            plan.append(entry)
        print(json.dumps({
            "ok": missing == 0,
            "mode": "dry_run",
            "doc": args.doc,
            "body_width_cm": round(box_w, 2),
            "max_height_cm": max_h,
            "images_in_doc_before": len(doc.inline_shapes),
            "plan": plan,
        }, ensure_ascii=False, indent=1))
        return 0 if missing == 0 else 1

    # ---------- 实跑：就地改或另存，一次成活（不做"先改原对象再重开"的两遍） ----------
    out = args.out or args.doc
    if os.path.abspath(out) != os.path.abspath(args.doc):
        shutil.copy2(args.doc, out)
        doc = docx.Document(out)
    before_total = len(doc.inline_shapes)

    report, missing = [], 0
    for job in jobs:
        entry = {"anchor": job.get("anchor", "")[:40], "status": ""}
        ok = insert_job(job, entry)
        if not ok:
            missing += 1
        report.append(entry)
    doc.save(out)

    after_total = len(docx.Document(out).inline_shapes)
    delta = after_total - before_total
    print(json.dumps({
        "ok": missing == 0,
        "mode": "apply",
        "out": out,
        "body_width_cm": round(box_w, 2),
        "images_before": before_total,
        "images_after": after_total,
        "inserted": delta,
        "page_expectation": f"若无额外分页，新页数应 ≈ 原页数 + {delta}；"
                            f"不符即有图被挤同页或溢页（转 PDF 后 ComputeStatistics(2) 核对）",
        "plan": report,
    }, ensure_ascii=False, indent=1))
    return 0 if missing == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
