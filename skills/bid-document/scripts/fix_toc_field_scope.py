# -*- coding: utf-8 -*-
"""
fix_toc_field_scope.py — 把误落在 TOC 域内部的内容移出域外

背景（2026-11-09/11-12 某国企单位实战）：
  文档里手工插的表格/说明常在排版上看着位于目录下方，实际却落在
  TOC 的 fldChar 域"结果区"内部。症状是：Word 里一按"更新目录"或 F9，
  这些内容整块被清空重建，表格数少 1、页码域变空。

  最迷惑的是位置判断——它长得像目录之外的内容。

根因：
  TOC 域结构 = fldChar(begin) + instrText("TOC ...") + fldChar(separate)
              + [目录条目...] + fldChar(end)
  目录条目自身是嵌套的 PAGEREF 域（各自 begin/separate/end 闭合），
  所以**不能用"fldChar 深度归零"来定位 TOC 结束**，必须从 instrText
  含 TOC 的段开始单独追踪。

修复：
  不是搬表格（会破坏版面），而是把那个纯 w:fldChar end 段**前移到
  目录最后一条之后**，让域在目录末条闭合。

用法：
  # 只看结构（诊断）
  python fix_toc_field_scope.py --doc a.docx --diagnose

  # 修复（自动找 TOC 域尾与最后一条目录）
  python fix_toc_field_scope.py --doc a.docx --fix

  # 修复后校验：更新目录两轮，表格数必须恒定
  python fix_toc_field_scope.py --doc a.docx --verify

退出码：0 正常；1 结构异常（需人工看）
"""
import argparse
import os
import sys

import docx
from docx.oxml.ns import qn


def ptext(el):
    return ''.join(n.text or '' for n in el.iter(qn('w:t'))).strip()


def find_toc_span(kids):
    """返回 (instr_idx, end_idx)；找不到返回 (None, None)"""
    instr_i = None
    for i, c in enumerate(kids):
        for it in c.iter(qn('w:instrText')):
            if 'TOC' in (it.text or ''):
                instr_i = i
                break
        if instr_i is not None:
            break
    if instr_i is None:
        return None, None

    depth, started, end_i = 0, False, None
    for i in range(instr_i, len(kids)):
        for fc in kids[i].iter(qn('w:fldChar')):
            t = fc.get(qn('w:fldCharType'))
            if t == 'begin':
                depth += 1
                started = True
            elif t == 'end':
                depth -= 1
                if started and depth <= 0:
                    end_i = i
                    break
        if end_i is not None:
            break
    return instr_i, end_i


def diagnose(path):
    d = docx.Document(path)
    kids = list(d.element.body.iterchildren())
    instr_i, end_i = find_toc_span(kids)

    print(f'文档: {os.path.basename(path)}')
    print(f'  表格数: {len(d.tables)}')
    print(f'  段落数: {len(d.paragraphs)}')

    if instr_i is None:
        print('  ✗ 未找到 TOC 域')
        return 1
    if end_i is None:
        print('  ✗ TOC 域未闭合（fldChar end 缺失）')
        return 1

    print(f'  TOC instrText 在 body[{instr_i}]')
    print(f'  TOC 域闭合于 body[{end_i}]')

    between = kids[instr_i + 1:end_i]
    tabs_in = [i for i, c in enumerate(between) if c.tag == qn('w:tbl')]
    print(f'  域内元素 {len(between)} 个，其中表格 {len(tabs_in)} 个')

    if tabs_in:
        print('  ⚠️ 域内有表格 —— 更新目录时会被清空！')
        for i in tabs_in:
            el = between[i]
            first = ''
            for p in el.iter(qn('w:p')):
                first = ptext(p)
                if first:
                    break
            print(f'     表格#{i} 首行: {first[:60]}')
        print('  → 用 --fix 修复')
        return 1

    print('  ✓ 域内无表格，结构正常')
    return 0


def fix(path, backup=True):
    d = docx.Document(path)
    body = d.element.body
    kids = list(body.iterchildren())
    instr_i, end_i = find_toc_span(kids)

    if instr_i is None or end_i is None:
        print('✗ TOC 域结构异常，无法自动修复')
        return 1

    between = kids[instr_i + 1:end_i]
    if not any(c.tag == qn('w:tbl') for c in between):
        print('✓ 域内无表格，无需修复')
        return 0

    end_par = kids[end_i]
    # 找最后一条目录条目 = 域内最后一个有文字且不是 end 段的段落
    last_toc = None
    for c in reversed(between):
        if c.tag == qn('w:p') and ptext(c):
            last_toc = c
            break
    if last_toc is None:
        print('✗ 未找到目录条目，无法定位插入点')
        return 1

    print(f'域结束段: 「{ptext(end_par)[:40]}」')
    print(f'目录末条: 「{ptext(last_toc)[:40]}」')

    if backup:
        bk = path.replace('.docx', '_before_tocfix.docx')
        d.save(bk)
        print(f'备份: {os.path.basename(bk)}')

    # 重建：把 end_par 前移到 last_toc 之后
    body.remove(end_par)
    # 若 end_par 原本就是只含 end 的空段，可直接前移；
    # 若含其他内容，只搬 fldChar end 那个 run
    last_toc.addnext(end_par)

    d.save(path)
    print('✓ 已把 fldChar end 前移到目录末条之后')
    print('  下一步：跑 --verify 确认更新目录后表格数不变')
    return 0


def verify(path):
    """用 Word COM 更新目录两轮，检查表格数是否恒定"""
    try:
        import win32com.client as win32
        import pythoncom
    except ImportError:
        print('✗ 需要 pywin32（win32com）')
        return 1

    pythoncom.CoInitialize()
    app = win32.DispatchEx('Word.Application')
    app.Visible = False
    app.DisplayAlerts = 0
    try:
        d = app.Documents.Open(os.path.abspath(path))
        d.Repaginate()
        n0 = d.Tables.Count
        print(f'打开: 表格 {n0}，页数 {d.ComputeStatistics(2)}')

        if d.TablesOfContents.Count:
            d.TablesOfContents(1).Update()
            d.Repaginate()
        n1 = d.Tables.Count
        print(f'更新目录后: 表格 {n1}，页数 {d.ComputeStatistics(2)}')

        d.Fields.Update()
        d.Repaginate()
        n2 = d.Tables.Count
        print(f'F9 后: 表格 {n2}，页数 {d.ComputeStatistics(2)}')

        ok = (n0 == n1 == n2)
        if ok:
            print(f'✓ 表格数恒定 {n0}，TOC 域结构健康')
            d.Save()
        else:
            print(f'✗ 表格数变化 {n0}→{n1}→{n2}，仍有内容落在 TOC 域内')
        d.Close(True)
        return 0 if ok else 1
    finally:
        app.Quit()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True)
    ap.add_argument('--diagnose', action='store_true')
    ap.add_argument('--fix', action='store_true')
    ap.add_argument('--verify', action='store_true')
    ap.add_argument('--no-backup', action='store_true')
    a = ap.parse_args()

    if not os.path.exists(a.doc):
        print(f'✗ 文件不存在: {a.doc}')
        return 1

    rc = 0
    if a.diagnose:
        rc |= diagnose(a.doc)
    if a.fix:
        rc |= fix(a.doc, backup=not a.no_backup)
    if a.verify:
        rc |= verify(a.doc)
    if not (a.diagnose or a.fix or a.verify):
        rc = diagnose(a.doc)
    return rc


if __name__ == '__main__':
    sys.exit(main())
