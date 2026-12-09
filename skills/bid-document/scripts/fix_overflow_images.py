# -*- coding: utf-8 -*-
"""修复 gsxt 章节：一个段落塞 3 张图导致溢出成空白页。

问题：三张 15.92x7.61cm 图挤在同一段落 → 总高 22.8cm + 标题/说明段，
超出 A4 版心可用高度 → 第 3 张被挤出页面，产生只有页脚的空白页。

修复：
  1) 把同一段落里的多张图拆成多个独立段落（每图一段，居中、无首行缩进）
  2) 图宽从 15.92cm 收到 15.5cm，保持等比
  3) 若仍超页，按可用高度自动等比压缩
  4) 图下补"（图N）"式极简分隔不另加文字，避免再次撑破

用法：
  python fix_overflow_images.py --doc a.docx --title "4、国家企业信用信息公示系统" --max-height 22.0
"""
import argparse
import copy
import os
import sys

import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")

EMU_PER_CM = 360000


def iter_images_in_para(p_el):
    """返回段落内的所有 drawing 容器（inline/anchor）。"""
    return (p_el.findall('.//' + qn('wp:inline')) +
            p_el.findall('.//' + qn('wp:anchor')))


def set_extent(draw, width_cm, height_cm):
    ext = draw.find('.//' + qn('wp:extent'))
    if ext is not None:
        ext.set('cx', str(int(width_cm * EMU_PER_CM)))
        ext.set('cy', str(int(height_cm * EMU_PER_CM)))
    # 同步 a:ext（图形本体尺寸）
    for aext in draw.findall('.//' + qn('a:ext')):
        aext.set('cx', str(int(width_cm * EMU_PER_CM)))
        aext.set('cy', str(int(height_cm * EMU_PER_CM)))


def new_pic_para(doc, drawing_el):
    """用给定 drawing 元素造一个新段落（居中、无缩进、行距1）。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.first_line_indent = Pt(0)
    pf.left_indent = Pt(0)
    pf.space_before = Pt(2)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.0
    # 把 drawing 挂到新段落的 run 里
    run = p.add_run()
    run._r.append(copy.deepcopy(drawing_el))
    return p


def fix(doc_path, title_prefix, max_total_h=22.0, target_w=15.5):
    doc = docx.Document(doc_path)
    body = doc.element.body

    # 定位目标段：标题段之后、下一个同级标题之前，含多图的段落
    target = None
    in_section = False
    for el in list(body.iterchildren()):
        if el.tag != qn('w:p'):
            continue
        txt = ''.join(n.text or '' for n in el.iter(qn('w:t'))).strip()
        if txt.startswith(title_prefix):
            in_section = True
            continue
        if not in_section:
            continue
        # 段内图数
        n = len(iter_images_in_para(el))
        if n > 1:
            target = el
            break
        # 遇到下一个编号标题（如 "5、"）就停
        if txt[:2] in ('5、', '6、', '7、'):
            break

    if target is None:
        print("[SKIP] 未找到含多图的段落（可能已修复）")
        return 0

    draws = iter_images_in_para(target)
    print("[INFO] 命中段落含 %d 张图" % len(draws))

    # 高度预算：总高不超过 max_total_h，宽度不超 target_w
    ratios = []
    for dr in draws:
        ext = dr.find('.//' + qn('wp:extent'))
        cx = int(ext.get('cx')); cy = int(ext.get('cy'))
        ratios.append(cy / cx)
    total_ratio = sum(ratios)
    h_each = max_total_h / len(draws)
    w_by_h = h_each / (total_ratio / len(draws))
    w = min(target_w, w_by_h)
    print("[PLAN] 每张宽 %.2fcm，高约 %.2fcm，总高约 %.2fcm"
          % (w, w * (total_ratio / len(draws)), w * total_ratio))

    # 拆段落：先造新段（从后往前插，避免位置漂移）
    anchor = target
    for i, dr in enumerate(draws):
        set_extent(dr, w, w * ratios[i])
        p_new = new_pic_para(doc, dr)
        # 从原段落移除该图
        dr.getparent().remove(dr)
        # 新段落插到原段落之后（保持顺序：倒序插入时插在 anchor 后）
        anchor.addnext(p_new._p)
        anchor = p_new._p

    # 原段落若无内容则删除
    remain_txt = ''.join(n.text or '' for n in target.iter(qn('w:t'))).strip()
    if not remain_txt and not iter_images_in_para(target):
        target.getparent().remove(target)

    doc.save(doc_path)
    print("[OK] 已拆分为 %d 个独立图片段落，保存完成" % len(draws))
    return 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--title", default="4、国家企业信用信息公示系统")
    ap.add_argument("--max-height", type=float, default=22.0,
                    help="该节所有图的总高上限（cm），A4纵向版心约 22.9cm")
    ap.add_argument("--width", type=float, default=15.5)
    a = ap.parse_args()
    if not os.path.exists(a.doc):
        print("[FAIL] 文件不存在")
        return 2
    return fix(a.doc, a.title, a.max_height, a.width)


if __name__ == "__main__":
    sys.exit(main())
