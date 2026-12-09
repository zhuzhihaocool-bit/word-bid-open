#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
cert_page_layout.py — 人员资格证明材料「一份证明文件一页」排版

治的是这三件事（都来自 2026-11 某省级电网公司 XXX 包1 的反复返工）：
  1) 图太小/太大：按原图宽高比算到版心内，横版证书 15.5cm 宽就是上限
  2) 两图挤一页 / 一图一页来回改：--mode 一键切换
  3) 标题被 pageBreakBefore 甩成孤立页：标题不加分页，只给第 2 张起的图加

用法：
  # 体检：看每人的证书图数量、原图比例、当前显示尺寸
  python cert_page_layout.py --doc x.docx --action report

  # 一图一页（默认口径）：整页宽 + 第2张起分页
  python cert_page_layout.py --doc x.docx --action apply --mode one_per_page --in-place

  # 两图一页（省页用）：缩到 11.5cm + 去掉全部图段分页
  python cert_page_layout.py --doc x.docx --action apply --mode two_per_page --in-place

  # 只处理某个人
  python cert_page_layout.py --doc x.docx --action apply --mode one_per_page --person 某某

区间定位：从「姓名标题段」到「下一个人名标题段」之间的段落，
按"② 资格证明材料" 与 "③ ..." 之间认定为证书区（可用 --start/--end 覆盖）。
"""
import argparse
import io
import json
import os
import sys

import docx
from docx.oxml import OxmlElement
from lxml import etree

try:
    from PIL import Image
except ImportError:
    Image = None

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
EMU = 360000


def ptext(el):
    return ''.join((x.text or '') for x in el.iter(W + 't')).strip()


def usable_box(doc):
    """版心可用宽高（cm）"""
    s = doc.sections[0]
    return (s.page_width.cm - s.left_margin.cm - s.right_margin.cm,
            s.page_height.cm - s.top_margin.cm - s.bottom_margin.cm)


def find_person_blocks(doc):
    """返回 [(姓名, 起始段索引, 结束段索引)]，按 body 中 p 的顺序"""
    ps = doc.element.body.findall(W + 'p')
    heads = []
    import re
    for i, p in enumerate(ps):
        t = ptext(p)
        # "1 某某" / "1. 某某" 这类
        m = re.match(r'^\s*(\d{1,2})[\s\.．、]+([\u4e00-\u9fa5]{2,5})\s*$', t)
        if m:
            heads.append((m.group(2), i))
    out = []
    for k, (nm, i) in enumerate(heads):
        end = heads[k + 1][1] if k + 1 < len(heads) else len(ps)
        out.append((nm, i, end))
    return ps, out


def cert_range(ps, start, end):
    """在某人的区间里，取「② 资格证明材料」到「③ ...」之间的段落索引"""
    i2 = i3 = None
    for j in range(start, end):
        t = ptext(ps[j])
        if t.startswith('②') and '资格' in t:
            i2 = j
        elif i2 is not None and t.startswith('③'):
            i3 = j
            break
    if i2 is None:
        return None, None
    if i3 is None:
        i3 = end
    return i2, i3


def img_ratio(doc, el):
    blip = el.find('.//' + A + 'blip')
    if blip is None:
        return None
    rid = blip.get(R + 'embed')
    part = doc.part.related_parts.get(rid)
    if part is None:
        return None
    if Image is None:
        return None
    try:
        im = Image.open(io.BytesIO(part._blob))
        w, h = im.size
        return (w, h, h / w)
    except Exception:
        return None


def set_extent(el, w_cm, h_cm):
    for tag in (WP + 'extent', A + 'ext'):
        for x in el.iter(tag):
            x.set('cx', str(int(w_cm * EMU)))
            x.set('cy', str(int(h_cm * EMU)))


def get_extent(el):
    for e in el.iter(WP + 'extent'):
        return (int(e.get('cx')) / EMU, int(e.get('cy')) / EMU)
    return None


def add_pbb(el):
    ppr = el.find(W + 'pPr')
    if ppr is None:
        ppr = etree.Element(W + 'pPr')
        el.insert(0, ppr)
    if ppr.find(W + 'pageBreakBefore') is not None:
        return False
    pbb = etree.Element(W + 'pageBreakBefore')
    kn = ppr.find(W + 'keepNext')
    if kn is not None:
        kn.addnext(pbb)
    else:
        ppr.insert(0, pbb)
    return True


def del_pbb(el):
    ppr = el.find(W + 'pPr')
    if ppr is None:
        return 0
    n = 0
    for b in ppr.findall(W + 'pageBreakBefore'):
        ppr.remove(b)
        n += 1
    return n


def main():
    ap = argparse.ArgumentParser(description='人员资格证明材料「一份证明文件一页」排版')
    ap.add_argument('--doc', required=True)
    ap.add_argument('--action', default='report', choices=['report', 'apply'])
    ap.add_argument('--mode', default='one_per_page',
                    choices=['one_per_page', 'two_per_page'])
    ap.add_argument('--person', default='', help='只处理某人（姓名精确匹配）')
    ap.add_argument('--max-w', type=float, default=0.0, help='覆盖最大宽 cm（默认按版心）')
    ap.add_argument('--max-h', type=float, default=0.0, help='覆盖最大高 cm')
    ap.add_argument('--in-place', action='store_true')
    ap.add_argument('--out', default='')
    ap.add_argument('--json', action='store_true')
    args = ap.parse_args()

    if not os.path.exists(args.doc):
        print(json.dumps({'error': 'file not found', 'doc': args.doc}, ensure_ascii=False))
        return 2

    doc = docx.Document(args.doc)
    uw, uh = usable_box(doc)
    max_w = args.max_w or round(uw - 0.42, 2)
    max_h = args.max_h or round(uh - 4.3, 2)

    if args.mode == 'two_per_page':
        max_w = args.max_w or 11.5
        max_h = args.max_h or 11.8

    ps, persons = find_person_blocks(doc)
    if not persons:
        print(json.dumps({'error': '未找到"序号 姓名"形式的人员标题', 'doc': args.doc},
                         ensure_ascii=False))
        return 3

    report = []
    changed_imgs = 0
    added_pbb = 0
    removed_pbb = 0

    for nm, s, e in persons:
        if args.person and nm != args.person:
            continue
        i2, i3 = cert_range(ps, s, e)
        if i2 is None:
            report.append({'person': nm, 'status': 'no_cert_section'})
            continue

        pics = [ps[j] for j in range(i2, i3) if ps[j].find('.//' + A + 'blip') is not None]
        item = {'person': nm, 'images': len(pics), 'detail': []}

        for k, el in enumerate(pics):
            info = img_ratio(doc, el)
            cur = get_extent(el)
            rec = {'idx': k + 1, 'cur_cm': [round(x, 2) for x in cur] if cur else None}
            if info:
                w, h, ratio = info
                rec['px'] = [w, h]
                rec['ratio'] = round(ratio, 3)
                nw = max_w
                nh = nw * ratio
                if nh > max_h:
                    nh = max_h
                    nw = nh / ratio
                rec['new_cm'] = [round(nw, 2), round(nh, 2)]
                if args.action == 'apply':
                    set_extent(el, nw, nh)
                    changed_imgs += 1
            item['detail'].append(rec)

            if args.action == 'apply':
                if args.mode == 'one_per_page':
                    # 首图不分页（与标题说明同页），第2张起分页
                    if k == 0:
                        removed_pbb += del_pbb(el)
                    else:
                        if add_pbb(el):
                            added_pbb += 1
                else:
                    removed_pbb += del_pbb(el)

        # 两图一页模式：图注段的分页也清掉
        if args.action == 'apply' and args.mode == 'two_per_page':
            for j in range(i2, i3):
                if ps[j].find('.//' + A + 'blip') is None:
                    removed_pbb += del_pbb(ps[j])

        report.append(item)

    if args.action == 'apply':
        if args.in_place:
            out = args.doc
        elif args.out:
            out = args.out
        else:
            base, ext = os.path.splitext(args.doc)
            out = base + '_certlayout' + ext
        doc.save(out)
        result = {
            'doc': out, 'mode': args.mode, 'box_cm': [round(uw, 2), round(uh, 2)],
            'max_cm': [max_w, max_h], 'images_resized': changed_imgs,
            'pagebreak_added': added_pbb, 'pagebreak_removed': removed_pbb,
            'persons': report,
        }
    else:
        result = {
            'doc': args.doc, 'mode': '(report)', 'box_cm': [round(uw, 2), round(uh, 2)],
            'would_use_cm': [max_w, max_h], 'persons': report,
        }

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"文档: {result['doc']}")
        print(f"版心: {uw:.2f} x {uh:.2f} cm | 图最大: {max_w:.2f} x {max_h:.2f} cm | 模式: {args.mode}")
        if args.action == 'apply':
            print(f"缩放 {changed_imgs} 张 | 加分页 {added_pbb} | 清分页 {removed_pbb}")
        print()
        for it in report:
            if it.get('status'):
                print(f"  {it['person']}: {it['status']}")
                continue
            print(f"  {it['person']}: {it['images']} 张")
            for d in it['detail']:
                cur = d.get('cur_cm')
                new = d.get('new_cm')
                px = d.get('px')
                line = f"    [{d['idx']}] "
                if px:
                    line += f"{px[0]}x{px[1]} 比例{d['ratio']} "
                if cur:
                    line += f"现 {cur[0]}x{cur[1]} "
                if new:
                    line += f"-> {new[0]}x{new[1]} cm"
                print(line)
    return 0


if __name__ == '__main__':
    sys.exit(main())
