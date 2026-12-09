# -*- coding: utf-8 -*-
"""
ref_audit.py — 交叉引用体检：查「页码全错」的真因（书签指向错位 / 静态数字冒充域）

为什么需要：
  评分索引表、资格审查索引表里的"页码"列，肉眼看是错的（业绩标 70，实际 75）。
  第一反应是"数字填错了"，于是手工改数字 —— 但格子里装的其实是 PAGEREF 域，
  改数字只改"域缓存结果"，谁按一次 F9 就变回错的。真因通常是：
    ① 域指向的书签打在了别的位置（bk30 打在"8.不动产登记证书"上，却用来显示业绩页码）
    ② 多个不同评分项共用一个书签（bk33 被 7 行共用 → 7 行永远同一个页码）
    ③ 本该是域的格子是死数字（静态），删页/加页后不会跟着变

  本工具纯读 XML，不打开 Word：列出所有书签的锚点文字、所有 PAGEREF 域的
  指向与显示值，并给出三类判定。改数字之前先跑一遍，能省掉一轮返工。

用法：
  python ref_audit.py --doc 标书.docx
  python ref_audit.py --doc 标书.docx --json out.json

判定口径：
  MISS        引用的书签在文档里不存在（导出后必显示"错误！未找到引用源"）
  SHARED      同一书签被 N(>=2) 个不同主题的域共用 —— 至少有 N-1 个是错的
  SUSPECT     书签锚点文字与该行主题无明显关联（分层判断，需人工确认）
  STATIC      页码列里是死数字而不是域 —— 内容一变就失准
"""
import argparse
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

sys.stdout.reconfigure(encoding='utf-8')

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

# 主题分类词表：同组内任一命中即视为"同类"，避免"房地产估价师配置 → 人员表"这种误报。
# 刻意把「纳税」与「社保」分到两组——"纳税凭据"指向"社保证明图"是真错，必须报出来。
FAMILIES = {
    '人员': ['人员', '估价师', '评估师', '工程师', '团队', '姓名', '执业资格'],
    '证照': ['执照', '备案', '资质', '证书编号', '资格证'],
    '税务': ['纳税', '完税', '税收'],
    '社保': ['社保', '社会保险', '参保', '缴费明细'],
    '财务': ['财务', '审计报告', '资信'],
    '信用': ['信用', '失信', '违法记录', '行政处罚', '不良记录'],
    '业绩': ['业绩', '案例', '项目情况', '合同'],
    '制度': ['制度', '规程', '守则', '岗位职责', '管理办法'],
    '方案': ['方案', '措施', '工作流程', '实施', '保障'],
    '保密': ['保密'],
    '档案': ['档案'],
    '廉洁': ['廉洁'],
    '声明': ['声明', '承诺书'],
    '报价': ['报价', '收费', '价格', '开标一览'],
}


def _families_of(text):
    got = set()
    for fam, kws in FAMILIES.items():
        if any(k in text for k in kws):
            got.add(fam)
    return got


def _same_family(a, b):
    """两段文字是否同属至少一个主题类；都没有可识别关键词时返回 True（不报，避免噪声）"""
    fa, fb = _families_of(a), _families_of(b)
    if not fa or not fb:
        return True
    return bool(fa & fb)


def text_of(el):
    return ''.join(t.text or '' for t in el.iter(W + 't')).strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True)
    ap.add_argument('--json', default='', help='把结构化结果写到 JSON')
    ap.add_argument('--max-anchor', type=int, default=40, help='书签锚点文字截断长度')
    a = ap.parse_args()

    doc = os.path.abspath(a.doc)
    z = zipfile.ZipFile(doc)
    xml = z.read('word/document.xml').decode('utf-8')
    root = ET.fromstring(xml.encode('utf-8'))
    body = root.find(W + 'body')

    # ---------- 1. 收集书签锚点（按"书签所在段落"取文字，比"后一个 w:t"准确） ----------
    bookmarks = {}      # name -> anchor text
    order = []          # 保持文档顺序

    def scan_para(p):
        names = [b.get(W + 'name') for b in p.iter(W + 'bookmarkStart')]
        names = [n for n in names if n]
        if not names:
            return
        txt = text_of(p)
        for n in names:
            if n not in bookmarks:
                bookmarks[n] = ''
                order.append(n)
            if not bookmarks[n] and txt:
                bookmarks[n] = txt[:a.max_anchor]

    for p in body.iter(W + 'p'):
        scan_para(p)
    # 表格里也可能有书签（罕见），兜底扫一遍
    for el in body.iter(W + 'bookmarkStart'):
        n = el.get(W + 'name')
        if n and n not in bookmarks:
            bookmarks[n] = ''
            order.append(n)

    # ---------- 2. 收集表格里的 PAGEREF 域 + 所在行主题 ----------
    def collect_fields_in(container, ctx):
        """返回 [(目标书签, 显示值, 上下文说明)]"""
        out = []
        cur_target = None
        cur_disp = []
        in_field = False
        for el in container.iter():
            if el.tag == W + 'fldChar':
                t = el.get(W + 'fldCharType')
                if t == 'begin':
                    in_field = True
                    cur_target = None
                    cur_disp = []
                elif t == 'separate':
                    pass
                elif t == 'end':
                    if in_field and cur_target:
                        out.append((cur_target, ''.join(cur_disp).strip(), ctx))
                    in_field = False
                    cur_target = None
                    cur_disp = []
            elif el.tag == W + 'instrText':
                m = re.search(r'PAGEREF\s+([A-Za-z_][\w]*)', el.text or '')
                if m:
                    cur_target = m.group(1)
            elif el.tag == W + 't' and in_field and cur_target:
                cur_disp.append(el.text or '')
        return out

    # 按表格逐行取主题（第 1 列/第 2 列的非空文字），并找出页码列
    tables = body.findall(W + 'tbl')
    rows_report = []
    fields = []
    static_cells = []

    for ti, tbl in enumerate(tables, 1):
        trs = tbl.findall(W + 'tr')
        if not trs:
            continue
        # 表头
        head = [text_of(tc) for tc in trs[0].findall(W + 'tc')]
        page_col = None
        for ci, h in enumerate(head):
            if '页码' in h or '页次' in h:
                page_col = ci
                break
        for ri, tr in enumerate(trs[1:], 2):
            tcs = tr.findall(W + 'tc')
            if not tcs:
                continue
            # 主题：第一个"短且有字"的单元格（通常是序号后的名称列）
            subject = ''
            for tc in tcs[:3]:
                t = text_of(tc)
                if t and not re.fullmatch(r'[\d.、]+', t):
                    subject = t[:30]
                    break
            flds = collect_fields_in(tr, subject)
            for tgt, disp, subj in flds:
                fields.append({'table': ti, 'row': ri, 'subject': subj,
                               'target': tgt, 'display': disp})
            # 页码列是死数字？
            if page_col is not None and page_col < len(tcs):
                cell = tcs[page_col]
                has_fld = cell.find('.//' + W + 'fldChar') is not None
                val = text_of(cell)
                if not has_fld and re.fullmatch(r'\d{1,4}', val or ''):
                    static_cells.append({'table': ti, 'row': ri,
                                         'subject': subject, 'value': val})
            if flds:
                rows_report.append((ti, ri, subject, flds))

    # ---------- 3. 判定 ----------
    findings = []
    used = {}
    for f in fields:
        used.setdefault(f['target'], []).append(f)
        if f['target'] not in bookmarks:
            findings.append(('MISS', f, '书签不存在，导出后显示"错误！未找到引用源"'))

    for tgt, fs in used.items():
        subjects = {f['subject'] for f in fs if f['subject']}
        if len(fs) >= 2 and len(subjects) >= 2:
            findings.append(('SHARED', {'target': tgt, 'fields': fs},
                             '%d 个不同主题共用书签 %s —— 若这几项确实在同一节可接受，'
                             '否则除第一个外都是错的' % (len(subjects), tgt)))

    for f in fields:
        anchor = bookmarks.get(f['target'], '')
        subj = f['subject']
        if not anchor or not subj:
            continue
        if _same_family(subj, anchor):
            continue
        findings.append(('SUSPECT', f, '锚点"%s"与主题"%s"不属同一类'
                         % (anchor[:24], subj[:16])))

    for s in static_cells:
        findings.append(('STATIC', s, '页码列是死数字 %s，不随域更新' % s['value']))

    # ---------- 4. 输出 ----------
    print('=' * 78)
    print('交叉引用体检：%s' % os.path.basename(doc))
    print('=' * 78)
    print('书签 %d 个 | 表格 %d 张 | PAGEREF 域 %d 个 | 死数字页码 %d 处'
          % (len(bookmarks), len(tables), len(fields), len(static_cells)))

    print('\n-- 书签锚点（业务书签；目录 _Toc 已略）--')
    shown = 0
    for name in order:
        if name.startswith('_Toc'):
            continue
        print('  %-10s %s' % (name, bookmarks.get(name, '')[:a.max_anchor]))
        shown += 1
        if shown >= 40:
            print('  ...（仅显示前 40 个）')
            break

    print('\n-- 域指向明细 --')
    for ti, ri, subj, flds in rows_report:
        for tgt, disp, _ in flds:
            anchor = bookmarks.get(tgt, '<缺失>')
            flag = '' if anchor and tgt in bookmarks else '  <<'
            print('  表%-2d 行%-3d 主题=%-14s → %-8s 显示=%-5s 锚点=%s%s'
                  % (ti, ri, subj[:14], tgt, disp or '-', anchor[:24], flag))

    print('\n-- 判定 --')
    if not findings:
        print('  未发现问题。')
    cnt = {}
    for kind, payload, msg in findings:
        cnt[kind] = cnt.get(kind, 0) + 1
        if kind == 'SHARED':
            print('  [SHARED] %s' % msg)
        elif kind == 'STATIC':
            print('  [STATIC] 表%d 行%d %s —— %s'
                  % (payload['table'], payload['row'], payload['subject'][:16], msg))
        elif kind == 'MISS':
            print('  [MISS]   表%d 行%d %s → %s'
                  % (payload['table'], payload['row'], payload['subject'][:16], msg))
        else:
            print('  [SUSPECT] 表%d 行%d %s'
                  % (payload['table'], payload['row'], msg))

    print('\n小计: ' + ' / '.join('%s=%d' % (k, v) for k, v in sorted(cnt.items())) if cnt else '')

    if a.json:
        out = {
            'doc': doc,
            'bookmarks': {k: bookmarks.get(k, '') for k in order},
            'fields': fields,
            'static_page_cells': static_cells,
            'findings': [{'kind': k, 'msg': m} for k, _, m in findings],
        }
        with open(a.json, 'w', encoding='utf-8') as f:
            json.dump(out, f, ensure_ascii=False, indent=1)
        print('JSON 已写: %s' % a.json)

    # 有问题返回 1，纯健康返回 0
    return 1 if findings else 0


if __name__ == '__main__':
    sys.exit(main())
