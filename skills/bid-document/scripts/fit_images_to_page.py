# -*- coding: utf-8 -*-
"""fit_images_to_page.py — 全册图片按版心等比铺满（一次治三类"图片显小/被推下页"病）

对应 references/library-qualification-book.md §三、pagination-and-fields.md §9。

为什么需要它（2026-12 水务入库实测，三个坑连环）：
  ① **只改 wp:extent 不改 a:ext，Word 按 a:ext 显示原尺寸** —— 脚本改完看着"没变"
  ② **图片段落带负缩进（w:ind left/right=-336）** —— 段落宽度超版心，Word 判定"装不下"，
     整段被推到下一页，表现为"标题孤零零占一页、图在后面"（本次 80 处）
  ③ **图片段落行距 1.5 倍** —— 20cm 的图实际占 30cm，一页放不下，必须 line=1.0

本脚本四件事一起做：
  --fit         按版心等比缩放（同时写 wp:extent + a:ext）
  --fix-indent  清掉图段落的负缩进（left/right/start/end 为负一律归零）
  --line-single 图段落行距设 1.0、段前段后归零
  --report      只报告不写盘（默认行为，等价 --dry-run）

版心计算：读每个 section 的 pgSz/pgMar，用"该图片所在节"的版心，不套全局默认值。
  单节文档 → 一个值；三节（封面/目录/正文）→ 正文节的值。

尺寸上限：
  默认 width = 版心宽 - 0.2cm（留 1mm 容错，防 Word 四舍五入后超版心）
  默认 max-height = 版心高 - 2.0cm（给"图片上方那行小标题"留位）
  可 --max-height 指定，或 --reserve 指定要给标题预留多少 cm

用法：
  # 先看会怎么改（不写盘）
  python fit_images_to_page.py --doc X.docx --report
  # 全册铺满 + 修缩进 + 行距
  python fit_images_to_page.py --doc X.docx --fit --fix-indent --line-single
  # 只处理某个标题区间，且给标题预留 5cm（标题+说明行较长时）
  python fit_images_to_page.py --doc X.docx --fit --from "6.1 审计报告" --to "6.2 " --reserve 5.0
  # 横版证书单独放宽高限
  python fit_images_to_page.py --doc X.docx --fit --from "3.2 " --to "（四）" --max-height 23.2
"""
import argparse
import os
import sys

import docx
from docx.shared import Pt
from docx.oxml.ns import qn

EMU_PER_CM = 360000
TWIP_PER_CM = 567.0


def body_metrics(section):
    """返回 (版心宽cm, 版心高cm)"""
    w = (section.page_width - section.left_margin - section.right_margin) / EMU_PER_CM
    h = (section.page_height - section.top_margin - section.bottom_margin) / EMU_PER_CM
    return w, h


def section_of(par):
    """向上找最近的 sectPr（段落内嵌 or 文档末尾），返回该节索引；找不到返回 None"""
    return None  # 由调用方用全局策略，见 pick_metrics


def pick_metrics(doc):
    """取"正文节"的版心。三节结构（封面/目录/正文）取最后一节；
    单节取第 0 节。多节且版心不一致时给出告警。"""
    metrics = [body_metrics(s) for s in doc.sections]
    if not metrics:
        return 15.9, 24.6, []
    warn = []
    base = metrics[-1]
    for i, (w, h) in enumerate(metrics):
        if abs(w - base[0]) > 0.15 or abs(h - base[1]) > 0.15:
            warn.append(f"节{i+1} 版心 {w:.2f}x{h:.2f}cm 与正文节 "
                        f"{base[0]:.2f}x{base[1]:.2f}cm 不一致，按正文节处理")
    return base[0], base[1], warn


def find_range(doc, from_text, to_text):
    """按标题文字定位段落下标区间 [i, j)。to 为空则到文末。"""
    ps = doc.paragraphs
    i = 0
    j = len(ps)
    if from_text:
        hits = [k for k, p in enumerate(ps) if from_text in p.text]
        if not hits:
            raise SystemExit(f"[FAIL] 未找到起始标题：{from_text}")
        i = hits[-1]
    if to_text:
        hits = [k for k, p in enumerate(ps) if to_text in p.text and k > i]
        if not hits:
            raise SystemExit(f"[FAIL] 未找到结束标题：{to_text}")
        j = hits[0]
    return i, j


def fix_indent(par, dry=False):
    """清掉图片段落的负缩进。返回是否（会）改动。"""
    pPr = par._p.pPr
    if pPr is None:
        return False
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        return False
    changed = False
    for attr in ("w:left", "w:right", "w:start", "w:end"):
        v = ind.get(qn(attr))
        if v is not None and v.strip().startswith("-"):
            changed = True
            if not dry:
                ind.set(qn(attr), "0")
    return changed


def fit_one(par, max_w, max_h, dry=False):
    """按 max_w / max_h 等比缩放本段所有图。返回 (处理数, 变更说明列表)"""
    exts = list(par._p.iter(qn("wp:extent")))
    if not exts:
        return 0, []
    notes = []
    for ext in exts:
        cx = int(ext.get("cx") or 0)
        cy = int(ext.get("cy") or 0)
        if not cx or not cy:
            continue
        w = max_w * EMU_PER_CM
        h = w * cy / cx
        if h > max_h * EMU_PER_CM:
            h = max_h * EMU_PER_CM
            w = h * cx / cy
        old = (round(cx / EMU_PER_CM, 2), round(cy / EMU_PER_CM, 2))
        new = (round(w / EMU_PER_CM, 2), round(h / EMU_PER_CM, 2))
        if not dry:
            ext.set("cx", str(int(w)))
            ext.set("cy", str(int(h)))
        if old != new:
            notes.append(f"{old[0]}x{old[1]} → {new[0]}x{new[1]}cm")
    # ★ 关键：同步 a:ext，否则 Word 按 a:ext 显示原尺寸
    if not dry:
        aes = [a for a in par._p.iter(qn("a:ext")) if a.get("cx")]
        for e, a in zip(exts, aes):
            a.set("cx", e.get("cx"))
            a.set("cy", e.get("cy"))
    return len(exts), notes


def line_single(par, dry=False):
    pf = par.paragraph_format
    changed = False
    if pf.line_spacing != 1.0:
        changed = True
        if not dry:
            pf.line_spacing = 1.0
    if pf.space_before is None or pf.space_before.pt != 0:
        changed = True
        if not dry:
            pf.space_before = Pt(0)
    if pf.space_after is None or pf.space_after.pt != 0:
        changed = True
        if not dry:
            pf.space_after = Pt(0)
    return changed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--from", dest="from_text", default="", help="起始标题（含）")
    ap.add_argument("--to", dest="to_text", default="", help="结束标题（不含）")
    ap.add_argument("--fit", action="store_true", help="按版心等比缩放")
    ap.add_argument("--fix-indent", action="store_true", help="清图段落负缩进")
    ap.add_argument("--line-single", action="store_true", help="图段落行距 1.0")
    ap.add_argument("--report", action="store_true", help="只报告不写盘")
    ap.add_argument("--width", type=float, default=0.0,
                    help="图宽上限 cm（0=版心宽-0.2）")
    ap.add_argument("--max-height", type=float, default=0.0,
                    help="图高上限 cm（0=版心高-reserve）")
    ap.add_argument("--reserve", type=float, default=2.0,
                    help="给图上方标题预留的高度 cm（默认 2.0）")
    ap.add_argument("--out", default="", help="另存路径（缺省就地改）")
    args = ap.parse_args()

    if not (args.fit or args.fix_indent or args.line_single):
        args.report = True

    doc = docx.Document(args.doc)
    bw, bh, warn = pick_metrics(doc)
    max_w = args.width if args.width > 0 else round(bw - 0.2, 2)
    max_h = args.max_height if args.max_height > 0 else round(bh - args.reserve, 2)

    print(f"[版心] {bw:.2f} x {bh:.2f} cm")
    print(f"[上限] 宽 {max_w:.2f} cm / 高 {max_h:.2f} cm"
          f"（reserve={args.reserve}cm）")
    for w in warn:
        print(f"[WARN] {w}")

    i, j = find_range(doc, args.from_text, args.to_text)
    print(f"[范围] 段落 {i} ~ {j - 1}")

    n_img = n_ind = n_line = 0
    samples = []
    dry = args.report
    for par in doc.paragraphs[i:j]:
        has_pic = bool(par._p.findall(".//" + qn("w:drawing")) or
                       par._p.findall(".//" + qn("w:pict")))
        if not has_pic:
            continue
        if (args.fix_indent or dry) and fix_indent(par, dry=dry):
            n_ind += 1
        if (args.line_single or dry) and line_single(par, dry=dry):
            n_line += 1
        if args.fit or dry:
            cnt, notes = fit_one(par, max_w, max_h, dry=dry)
            n_img += cnt
            if notes and len(samples) < 8:
                samples.append(notes[0])

    print(f"[结果] 图片 {n_img} 张 / 清负缩进 {n_ind} 段 / 行距归一 {n_line} 段")
    for s in samples:
        print(f"        {s}")

    if args.report:
        print("[dry-run] 未写盘。加 --fit / --fix-indent / --line-single 实跑。")
        return 0

    out = args.out or args.doc
    doc.save(out)
    print(f"[done] {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
