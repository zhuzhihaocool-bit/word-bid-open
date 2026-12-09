# -*- coding: utf-8 -*-
"""业绩合同页批量插入资格审查/投标文件（丙客户项目沉淀，2026-10-13）

场景：资格审查文件「项目类似业绩」表格后，按项目插入 标题2 + 该项目全部合同页图片。
用法（先 dry-run 再实跑）：

    python insert_performance_evidence.py --doc <资格审查文件.docx> \
        --anchor "5、资产评估备案证明材料" --config perf.json --dry-run

perf.json 条目：
    [
      {"title": "北京国盛兴业投资有限公司拟解除租约所涉及的……资产评估",
       "images_dir": "D:/.../业绩_合同页图片/1-北京国盛兴业(2023-2-2190)", "width_cm": 15},
      ...
    ]

- anchor：插入位置锚点（新内容插到该段落**之前**），建议用下一节的标题文本
- 图片取 images_dir 下 *.jpg/*.jpeg/*.png 按文件名排序（命名规范：底稿编号_P页码.jpg，
  首张=合同封面，末张=签署页，排序即合同正确顺序）
- 标题用文档已有 Heading 2 样式（自动编号由样式带出，标题文本只写项目名称）
- 实跑后自动回读验证：每个标题下图片计数 + 总数比对，FAIL 即报退出码 2

依赖：python-docx（venv envs/default 已有，docxtpl 的依赖）。
运行：受管基础解释器 + PYTHONPATH 指向 venv site-packages，或 venv python。
注意：文件被 Word 占用时保存会 PermissionError——先让用户关闭 Word。
"""
import argparse
import glob
import json
import os
import sys

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt

IMG_EXTS = ('*.jpg', '*.jpeg', '*.png')


def find_anchor(doc, anchor_text):
    for p in doc.paragraphs:
        if p.text.strip().startswith(anchor_text):
            return p
    return None


def build_plan(doc, config, anchor_text):
    anchor = find_anchor(doc, anchor_text)
    if anchor is None:
        raise SystemExit(f'FAIL: 未找到锚点段落（startswith 匹配）: {anchor_text}')
    sec = doc.sections[0]
    avail = Emu(sec.page_width - sec.left_margin - sec.right_margin)
    plan = []
    for item in config:
        title = item['title']
        d = item['images_dir']
        files = []
        for ext in IMG_EXTS:
            files.extend(glob.glob(os.path.join(d, ext)))
        files = sorted(files)
        if not files:
            raise SystemExit(f'FAIL: {d} 下无图片')
        w = Cm(item.get('width_cm', 15))
        if w > avail:
            w = avail
        plan.append({'title': title, 'files': files, 'width': w})
    return anchor, plan


def dry_run(plan, anchor_text):
    print(f'[DRY-RUN] 锚点: {anchor_text}（内容将插到其之前）')
    total = 0
    for p in plan:
        print(f'  [H2] {p["title"][:40]}  <- {len(p["files"])}张')
        for f in p['files']:
            print(f'         {os.path.basename(f)}')
        total += len(p['files'])
    print(f'[DRY-RUN] 合计: {len(plan)}个标题, {total}张图片')


def insert(doc_path, anchor, plan):
    total = 0
    for p in plan:
        anchor.insert_paragraph_before(p['title'], style='Heading 2')
        for f in p['files']:
            para = anchor.insert_paragraph_before()
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.space_before = Pt(3)
            para.paragraph_format.space_after = Pt(3)
            para.add_run().add_picture(f, width=p['width'])
            total += 1
    doc.save(doc_path)
    return total


def verify(doc_path, plan):
    """回读验证：每个标题下 blip 图片计数、顺序、总数"""
    doc = docx.Document(doc_path)
    current = None
    stats = {}
    order = []
    for p in doc.paragraphs:
        t = p.text.strip()
        n = len(p._p.findall('.//' + qn('a:blip')))
        for pp in plan:
            if t == pp['title']:
                current = t
                stats[current] = 0
                order.append(current)
                break
        if current in stats:
            stats[current] += n
    ok = True
    for pp in plan:
        got = stats.get(pp['title'], -1)
        want = len(pp['files'])
        status = 'PASS' if got == want else 'FAIL'
        if got != want:
            ok = False
        print(f'  [{status}] {pp["title"][:30]}... 期望{want}张 实际{got}张')
    # 顺序校验
    want_order = [pp['title'] for pp in plan]
    if order != want_order:
        ok = False
        print(f'  [FAIL] 标题顺序异常: {order}')
    else:
        print(f'  [PASS] 标题顺序与配置一致')
    return ok


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True, help='目标 docx（资格审查/投标文件）')
    ap.add_argument('--anchor', required=True, help='锚点段落文本（startswith 匹配，内容插到其前）')
    ap.add_argument('--config', required=True, help='perf.json 配置')
    ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()

    with open(a.config, encoding='utf-8') as f:
        config = json.load(f)

    doc = docx.Document(a.doc)
    anchor, plan = build_plan(doc, config, a.anchor)

    if a.dry_run:
        dry_run(plan, a.anchor)
        return

    total = insert(a.doc, anchor, plan)
    print(f'已插入 {len(plan)}个标题 / {total}张图片，保存成功')
    print('--- 回读验证 ---')
    if not verify(a.doc, plan):
        sys.exit(2)
    print('验证全部 PASS')


if __name__ == '__main__':
    main()
