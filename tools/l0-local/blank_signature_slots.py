# -*- coding: utf-8 -*-
"""
blank_signature_slots.py — 把法人/被授权人签名栏改为下划线留空

需求场景（2026-11-12 某国企单位原话）：
  "所有的法人或被授权人签名的地方，用下划线空出来，不要写上具体内容"

处理规则：
  ✓ 「投标人代表签字：」「法定代表人签字、盖章：」「法定代表人或授权代表（签字）：」
    → 标签 + 冒号 + 带 w:u single 的全角空格×N
  ✓ 若冒号后已打印姓名（如「投标人代表签字：张三」）→ 删掉姓名
  ✗ 授权书正文填空条款（"我__系__的法定代表人"）→ 保留不动
  ✗ 「单位（盖章）：公司全称」→ 保留（只盖章不签名）
  ✗ 登记表"签字"空单元格 → 不动

为什么用 w:u 而不是打 ＿＿＿：
  全角下划线字符打印线条偏粗、与正文基线不齐；原生下划线属性与字体同步，
  打印更像正式表格。

用法：
  python blank_signature_slots.py --doc a.docx --dry-run     # 先看清单
  python blank_signature_slots.py --doc a.docx               # 执行
  python blank_signature_slots.py --doc a.docx --check       # 只校验

退出码：0 正常；1 有残留
"""
import argparse
import os
import re
import sys

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# 冒号后允许出现的签名类标签关键词
SIGN_LABELS = ('代表签字', '法定代表人')
# 标签必须符合的形态（排除"单位（盖章）"）
LABEL_PAT = re.compile(r'^(.*?(?:签字|签名|名章)[^\s：:]*)\s*[：:]\s*(.*)$')


def mk_ul_blank(n=10, size_half_pt=21):
    """带 single 下划线的全角空格 run（size_half_pt=21 → 10.5pt）"""
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    rf.set(qn('w:ascii'), '宋体')
    rf.set(qn('w:hAnsi'), '宋体')
    rf.set(qn('w:eastAsia'), '宋体')
    rPr.append(rf)
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), str(size_half_pt))
    rPr.append(sz)
    szcs = OxmlElement('w:szCs')
    szcs.set(qn('w:val'), str(size_half_pt))
    rPr.append(szcs)
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)
    r.append(rPr)
    t = OxmlElement('w:t')
    t.set(qn('xml:space'), 'preserve')
    t.text = '\u3000' * n
    r.append(t)
    return r


def has_underline(p):
    for r in p.runs:
        rPr = r._element.find(qn('w:rPr'))
        if rPr is not None and rPr.find(qn('w:u')) is not None:
            return True
    return False


def is_sign_slot(label):
    """是否属于应留空的签名栏"""
    if not any(k in label for k in SIGN_LABELS):
        return False
    # 允许：签字 / 签字、盖章 / 签字或名章 / （签字）
    return True


def run(doc_path, mode, width=10, keep_backup=True):
    d = docx.Document(doc_path)
    hits = []

    for i, p in enumerate(d.paragraphs):
        t = p.text.strip()
        if not t or '：' not in t and ':' not in t:
            continue
        m = LABEL_PAT.match(t)
        if not m:
            continue
        label, tail = m.group(1).strip(), m.group(2).strip()
        if not is_sign_slot(label):
            continue
        hits.append((i, label, tail, p, has_underline(p)))

    if not hits:
        print('未找到签名栏')
        return 0

    print(f'共 {len(hits)} 处签名栏：')
    for i, label, tail, _, ul in hits:
        flag = '已留空' if (ul and not tail) else ('待处理' if tail or not ul else '?')
        print(f'  P{i:<5} [{flag}] {label}：{tail!r}')

    if mode == 'check':
        bad = [(i, l, t) for i, l, t, _, ul in hits if t or not ul]
        print(f'\n校验：{len(bad)} 处未处理')
        return 0 if not bad else 1

    if mode == 'dry-run':
        return 0

    # 执行
    if keep_backup:
        bk = doc_path.replace('.docx', '_before_signblank.docx')
        d.save(bk)
        print(f'\n备份: {os.path.basename(bk)}')

    n = 0
    for i, label, tail, p, _ in hits:
        if not p.runs:
            continue
        keep = p.runs[0]
        keep.text = label + '：'
        for r in p.runs[1:]:
            r._element.getparent().remove(r._element)
        p._p.append(mk_ul_blank(width))
        n += 1

    d.save(doc_path)
    print(f'✓ 已处理 {n} 处')
    return 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True)
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--width', type=int, default=10, help='下划线宽度（全角空格数）')
    ap.add_argument('--no-backup', action='store_true')
    a = ap.parse_args()

    if not os.path.exists(a.doc):
        print(f'✗ 文件不存在: {a.doc}')
        return 1

    mode = 'check' if a.check else ('dry-run' if a.dry_run else 'apply')
    return run(a.doc, mode, a.width, not a.no_backup)


if __name__ == '__main__':
    sys.exit(main())
