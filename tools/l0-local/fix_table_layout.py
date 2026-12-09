# -*- coding: utf-8 -*-
"""fix_table_layout.py — 表格版面病批量修复

解决四类高频问题（2026-10 某土地发展中心项目实战沉淀）：
  1. 列宽过窄导致单字竖排        → action widths：按内容实测重算列宽，归一化到版心
  2. 表内多组 gridSpan 共存顾此失彼 → action split ：按行号拆成两张独立表，各设列宽
  3. 整块跳页留大片空白          → action flow  ：删 cantSplit / trHeight 改 atLeast / 表头 keepNext+tblHeader
  4. 不知道哪张表有病            → action report：逐表体检（超版心/多组span/锁死行/子表数）

用法：
  # 先体检（只读，不改文件）
  python fix_table_layout.py --doc 标书.docx --action report
  # 迭代：先看建议列宽，再实跑
  python fix_table_layout.py --doc 标书.docx --table 10 --action widths --dry-run
  python fix_table_layout.py --doc 标书.docx --table 10 --action all --out 标书_fixed.docx
  # 拆表（从第 9 行起搬到新表）
  python fix_table_layout.py --doc 标书.docx --table 9 --action split --split-at 9 --out 标书_fixed.docx

设计约定：
  - --table 用 1-based 序号（与 doc.tables 的 0-based 差 1），也支持 --header-match 文本匹配
  - 默认不改原文件，--out 指定输出；--in-place 才原地写（会先建 .bak）
  - 列宽估算：中文按字号 pt、英文数字按 0.5×字号 pt；长文本允许折 --max-lines 行，
    故所需宽度 = 总宽 / max_lines；再按 gridSpan 分摊到各列，取各列最大需求
  - 归一化后每列不低于 --min-tw（默认 700，防竖排）；短字段列刚性锁定但单列不超过版心22%
"""
import argparse
import copy
import os
import shutil
import sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

CM2TW = 567.0


# ---------------------------------------------------------------- 基础工具

def usable_width_tw(doc):
    """版心宽度（twips）"""
    s = doc.sections[-1]
    return int((s.page_width.cm - s.left_margin.cm - s.right_margin.cm) * CM2TW)


def cell_text(tc):
    """只取可见文本：排除 w:del / w:moveFrom 内的修订删除文本与域代码

    直接 itertext() 会把修订痕迹里已删除的 w:delText 也算进来，
    实测会把"序 号"读成"序 号序序 号号"，宽度估算虚高 3 倍。
    """
    out = []
    for t in tc.iter(qn('w:t')):
        anc, skip = t.getparent(), False
        while anc is not None:
            if anc.tag in (qn('w:del'), qn('w:moveFrom')):
                skip = True
                break
            anc = anc.getparent()
        if not skip and t.text:
            out.append(t.text)
    return ''.join(out).strip()


def text_width_pt(text, font_pt=10.5):
    """粗估文本单行宽度（pt）：中文按全角，英文/数字按半角"""
    cn = sum(1 for c in text if ord(c) > 127)
    en = len(text) - cn
    return cn * font_pt + en * font_pt * 0.5


PUNCT = '，。、；：（）()'

def is_short_field(txt, short_chars=12):
    """判断单元格是否为「不可断的短字段」

    纯长度判断不够：'2023年4月 / 2025年2月' 有 17 字符却必须单行，
    而 9 字符的 '报告打印、扫描归档' 反而应允许折行。
    故按「有无中文标点」区分：无标点的数字/日期/证号串 → 短字段。
    """
    if chr(10) in txt:
        return False
    if len(txt) <= short_chars:
        return True
    if len(txt) <= 26 and not any(c in txt for c in PUNCT):
        return True
    return False


def row_spans(tr):
    """该行各 tc 的 gridSpan 序列"""
    spans = []
    for tc in tr.findall(qn('w:tc')):
        span = 1
        tcPr = tc.find(qn('w:tcPr'))
        if tcPr is not None:
            gs = tcPr.find(qn('w:gridSpan'))
            if gs is not None:
                span = int(gs.get(qn('w:val')))
        spans.append(span)
    return spans


def grid_widths(table):
    grid = table._tbl.find(qn('w:tblGrid'))
    if grid is None:
        return []
    return [int(gc.get(qn('w:w')) or 0) for gc in grid.findall(qn('w:gridCol'))]


# ---------------------------------------------------------------- 体检

def diagnose(table, idx, usable_tw, verbose=False):
    trs = table._tbl.findall(qn('w:tr'))
    spans_set = {tuple(row_spans(tr)) for tr in trs}
    gw = grid_widths(table)
    total = sum(gw)

    cant = 0
    fixed_h = 0
    for tr in trs:
        trPr = tr.find(qn('w:trPr'))
        if trPr is None:
            continue
        if trPr.find(qn('w:cantSplit')) is not None:
            cant += 1
        for e in trPr.findall(qn('w:trHeight')):
            if e.get(qn('w:hRule')) in (None, 'exact'):
                fixed_h += 1

    # 分级：severe = 结构性缺陷（必须处理）；minor = 共性格格超宽（模板通病，可批量治）
    severe = []
    minor = []
    if len(spans_set) > 2:
        severe.append('存在 %d 组不同 gridSpan（共用列宽必顾此失彼，建议 split）' % len(spans_set))
    if cant:
        severe.append('%d 行带 cantSplit（禁止拆行，易整块跳页）' % cant)
    if fixed_h:
        severe.append('%d 行 trHeight 为固定值（应改 atLeast）' % fixed_h)
    if total > usable_tw + 20:
        minor.append('grid 合计 %d > 版心 %d（超 %.2fcm）'
                     % (total, usable_tw, (total - usable_tw) / CM2TW))

    if severe or verbose:
        print('[表%d] 行=%d 列=%d grid=%d(%.2fcm) span组=%d cantSplit=%d 固定行高=%d'
              % (idx + 1, len(trs), len(gw), total, total / CM2TW,
                 len(spans_set), cant, fixed_h))
        for p in severe + minor:
            print('    ✗ %s' % p)

    return {
        'table': idx + 1, 'rows': len(trs), 'cols': len(gw),
        'grid_total': total, 'span_groups': len(spans_set),
        'cant_split_rows': cant, 'fixed_height_rows': fixed_h,
        'severe': severe, 'minor': minor,
    }


# ---------------------------------------------------------------- 列宽重算

def compute_widths(table, usable_tw, font_pt=10.5, max_lines=2, min_tw=600,
                   short_chars=12, pad_tw=216, max_rigid_ratio=0.22):
    """按内容需求算列宽（twips），归一化到版心

    short_chars：字符数 ≤ 该值的单元格视为「短字段」（日期/数量/证号/性别），
    按**单行**计算宽度——这类内容折行会断成"2025.12—"+"2026.01"或
    数字串被拆开，实测极难看；只有真正的长文本才允许折 max_lines 行。
    """
    trs = table._tbl.findall(qn('w:tr'))
    ncol = len(grid_widths(table))
    if ncol == 0:
        return []

    need = [0.0] * ncol        # 折行后的最低需求（柔性）
    rigid = [0.0] * ncol       # 单行刚性需求（短字段列不可压）
    all_short = [True] * ncol  # 该列是否全部是短字段

    for ri, tr in enumerate(trs):
        ci = 0
        for tc in tr.findall(qn('w:tc')):
            span = 1
            tcPr = tc.find(qn('w:tcPr'))
            if tcPr is not None:
                gs = tcPr.find(qn('w:gridSpan'))
                if gs is not None:
                    span = int(gs.get(qn('w:val')))
            txt = cell_text(tc)
            if txt and ci < ncol:
                # 单元格左右内边距（Word 默认各 108 twips）必须计入，否则差 0.38cm 就会折行
                w_tw = text_width_pt(txt, font_pt) / 72 * 2.54 * CM2TW + pad_tw
                # 表头行永远按柔性（可折行）处理：表头折两行是常态，不应把列撑爆
                is_short = (ri > 0) and is_short_field(txt, short_chars)
                lines = 1 if is_short else max_lines
                per_col = w_tw / lines / span
                per_col_1 = w_tw / span          # 单行需求
                for k in range(span):
                    if ci + k < ncol:
                        need[ci + k] = max(need[ci + k], per_col)
                        rigid[ci + k] = max(rigid[ci + k], per_col_1)
                        # 表头行不参与「整列是否短字段」的判定（表头天生可折行）
                        if not is_short and ri > 0:
                            all_short[ci + k] = False
            ci += span

    # 短字段列本身不需要按单行撑满（如"12台"用不着 1.2cm），
    # 但日期/证号类必须保证单行。用 short_chars 已区分：
    #   rigid 只对「全列都是短字段 且 该列是最长短字段」生效 —— 直接取 rigid 即可。
    for i in range(ncol):
        if not all_short[i]:
            rigid[i] = 0.0
        # 单列刚性上限：短字段列再长也不能吃掉半个版面，超出则退化为折行
        rigid[i] = min(max(rigid[i], min_tw), int(usable_tw * max_rigid_ratio))

    rigid_total = sum(rigid[i] for i in range(ncol) if all_short[i])
    flex_idx = [i for i in range(ncol) if not all_short[i]]
    flex_need = [max(need[i], min_tw) for i in flex_idx]

    out = [0] * ncol
    for i in range(ncol):
        if all_short[i]:
            out[i] = int(round(rigid[i]))

    if rigid_total >= usable_tw:
        # 刚性列已超版心 —— 只能等比压缩并告警（该拆表或减列）
        print('    ! 短字段列的单行需求合计 %d 已超版心 %d，本表列数过多，建议拆表或缩小字号'
              % (rigid_total, usable_tw))
        scale = usable_tw / float(rigid_total + sum(flex_need) or 1)
        out = [max(int(round(w * scale)), 400) for w in
               [rigid[i] if all_short[i] else max(need[i], min_tw) for i in range(ncol)]]
    else:
        rest = usable_tw - rigid_total
        if flex_idx:
            fsum = sum(flex_need) or 1
            for j, i in enumerate(flex_idx):
                out[i] = max(int(round(flex_need[j] * rest / fsum)), min_tw)
        # 余额归最大柔性列
        diff = usable_tw - sum(out)
        if diff:
            if flex_idx:
                i_max = max(flex_idx, key=lambda i: out[i])
                out[i_max] += diff
            else:
                out[-1] += diff

    return out


def apply_widths(table, widths):
    tbl = table._tbl
    tblPr = tbl.tblPr

    # (1) tblLayout=fixed，且排在 tblCellMar / tblLook 之前（OOXML 顺序铁律）
    for e in tblPr.findall(qn('w:tblLayout')):
        tblPr.remove(e)
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    anchor = tblPr.find(qn('w:tblCellMar'))
    if anchor is None:
        anchor = tblPr.find(qn('w:tblLook'))
    if anchor is not None:
        anchor.addprevious(layout)
    else:
        tblPr.append(layout)

    # (2) gridCol
    grid = tbl.find(qn('w:tblGrid'))
    for gc, w in zip(grid.findall(qn('w:gridCol')), widths):
        gc.set(qn('w:w'), str(int(w)))

    # (3) 每 tc 的 tcW（按 gridSpan 累加）
    for tr in tbl.findall(qn('w:tr')):
        ci = 0
        for tc in tr.findall(qn('w:tc')):
            tcPr = tc.find(qn('w:tcPr'))
            if tcPr is None:
                tcPr = OxmlElement('w:tcPr')
                tc.insert(0, tcPr)
            span = 1
            gs = tcPr.find(qn('w:gridSpan'))
            if gs is not None:
                span = int(gs.get(qn('w:val')))
            wsum = sum(widths[ci:ci + span])
            for e in tcPr.findall(qn('w:tcW')):
                tcPr.remove(e)
            tcW = OxmlElement('w:tcW')
            tcW.set(qn('w:w'), str(int(wsum)))
            tcW.set(qn('w:type'), 'dxa')
            tcPr.insert(0, tcW)
            ci += span


# ---------------------------------------------------------------- 跳页修复

def relax_rows(table):
    """删 cantSplit、trHeight 改 atLeast、表头加 keepNext + tblHeader"""
    trs = table._tbl.findall(qn('w:tr'))
    changed = {'cantsplit': 0, 'trheight': 0, 'keepnext': 0, 'header': 0}

    for tr in trs:
        trPr = tr.find(qn('w:trPr'))
        if trPr is None:
            continue
        for e in trPr.findall(qn('w:cantSplit')):
            trPr.remove(e)
            changed['cantsplit'] += 1
        for e in trPr.findall(qn('w:trHeight')):
            if e.get(qn('w:hRule')) != 'atLeast':
                e.set(qn('w:hRule'), 'atLeast')
                changed['trheight'] += 1

    # 表头：首个含文字的行 —— 跨页重复 + 与下一行同页
    if trs:
        head = trs[0]
        trPr = head.find(qn('w:trPr'))
        if trPr is None:
            trPr = OxmlElement('w:trPr')
            head.insert(0, trPr)
        if trPr.find(qn('w:tblHeader')) is None:
            trPr.append(OxmlElement('w:tblHeader'))
            changed['header'] += 1
        for tc in head.findall(qn('w:tc')):
            for p in tc.findall(qn('w:p')):
                pPr = p.find(qn('w:pPr'))
                if pPr is None:
                    pPr = OxmlElement('w:pPr')
                    p.insert(0, pPr)
                if pPr.find(qn('w:keepNext')) is None:
                    ps = pPr.find(qn('w:pStyle'))
                    if ps is not None:
                        ps.addnext(OxmlElement('w:keepNext'))
                    else:
                        pPr.insert(0, OxmlElement('w:keepNext'))
                    changed['keepnext'] += 1
    return changed


# ---------------------------------------------------------------- 拆表

def split_table(doc, table, split_at, usable_tw):
    """从第 split_at 行（1-based）起搬到同结构的新表，中间插空段"""
    tbl = table._tbl
    trs = tbl.findall(qn('w:tr'))
    if not (1 < split_at <= len(trs)):
        raise SystemExit('--split-at 越界：表共 %d 行，split_at=%d' % (len(trs), split_at))

    tbl2 = copy.deepcopy(tbl)
    for tr in tbl2.findall(qn('w:tr')):
        tbl2.remove(tr)
    moved = 0
    for tr in trs[split_at - 1:]:
        tbl.remove(tr)
        tbl2.append(tr)
        moved += 1

    spacer = OxmlElement('w:p')
    tbl.addnext(spacer)
    spacer.addnext(tbl2)
    return moved


# ---------------------------------------------------------------- 定位表

def pick_tables(doc, table_no=None, header_match=None):
    if header_match:
        hit = []
        for i, t in enumerate(doc.tables):
            try:
                head = ' | '.join(c.text.strip() for c in t.rows[0].cells)
            except Exception:
                continue
            if header_match in head:
                hit.append(i)
        return hit
    if table_no:
        if not (1 <= table_no <= len(doc.tables)):
            raise SystemExit('--table %d 越界，文档共 %d 张表' % (table_no, len(doc.tables)))
        return [table_no - 1]
    return list(range(len(doc.tables)))


# ---------------------------------------------------------------- 主流程

def main():
    ap = argparse.ArgumentParser(description='表格版面病批量修复')
    ap.add_argument('--doc', required=True)
    ap.add_argument('--table', type=int, default=None, help='1-based 表序号')
    ap.add_argument('--header-match', default=None, help='按首行表头文本定位')
    ap.add_argument('--action', default='report',
                    choices=['report', 'widths', 'flow', 'split', 'all'])
    ap.add_argument('--split-at', type=int, default=None, help='拆表起点行（1-based）')
    ap.add_argument('--max-lines', type=int, default=2, help='长文本允许折行数')
    ap.add_argument('--font-pt', type=float, default=10.5)
    ap.add_argument('--min-tw', type=int, default=700)
    ap.add_argument('--out', default=None, help='输出文件（默认不写盘，仅 dry-run 报告）')
    ap.add_argument('--in-place', action='store_true', help='原地修改（自动 .bak 备份）')
    ap.add_argument('--dry-run', action='store_true', help='只报告不写盘')
    ap.add_argument('--verbose', action='store_true', help='report 时逐表全打印（默认只印有问题的）')
    args = ap.parse_args()

    if not os.path.exists(args.doc):
        raise SystemExit('文件不存在: %s' % args.doc)

    doc = Document(args.doc)
    usable_tw = usable_width_tw(doc)
    targets = pick_tables(doc, args.table, args.header_match)
    if not targets:
        raise SystemExit('未定位到目标表（header_match=%r）' % args.header_match)

    print('版心宽度: %d twips (%.2fcm)；目标表: %s'
          % (usable_tw, usable_tw / CM2TW, [i + 1 for i in targets]))

    summary = {'usable_tw': usable_tw, 'tables': []}

    if args.action == 'report':
        for i in targets:
            summary['tables'].append(diagnose(doc.tables[i], i, usable_tw, args.verbose))
        sev = [t for t in summary['tables'] if t['severe']]
        over = [t for t in summary['tables'] if t['minor']]
        print('\n—— 体检结论：共 %d 表；结构性缺陷 %d 表；grid 超版心 %d 表（模板通病，可批量治）'
              % (len(summary['tables']), len(sev), len(over)))
        if sev:
            print('   需处理（按表号）：%s' % [t['table'] for t in sev])
        print('\nREPORT_JSON ' + json_dump(summary))
        return 0

    for i in targets:
        t = doc.tables[i]
        info = {'table': i + 1}

        if args.action in ('flow', 'all'):
            ch = relax_rows(t)
            info['flow'] = ch
            print('[表%d] 跳页修复: 删cantSplit=%d, trHeight→atLeast=%d, 表头tblHeader=%d, keepNext=%d'
                  % (i + 1, ch['cantsplit'], ch['trheight'], ch['header'], ch['keepnext']))

        if args.action == 'split' or (args.action == 'all' and args.split_at is not None):
            if args.split_at is None:
                raise SystemExit('--action split 需同时给 --split-at')
            moved = split_table(doc, t, args.split_at, usable_tw)
            info['split_moved_rows'] = moved
            print('[表%d] 拆表: 第 %d 行起 %d 行搬到新表（新表索引 %d）'
                  % (i + 1, args.split_at, moved, i + 2))
            if args.action == 'split':
                continue

        if args.action in ('widths', 'all', 'split'):
            t2 = doc.tables[i]
            w = compute_widths(t2, usable_tw, args.font_pt, args.max_lines, args.min_tw)
            if w:
                print('[表%d] 建议列宽(twips): %s  合计=%d' % (i + 1, w, sum(w)))
                info['widths'] = w
                if not args.dry_run:
                    apply_widths(t2, w)

        summary['tables'].append(info)

    if args.dry_run:
        print('\n[dry-run] 未写盘。确认无误后去掉 --dry-run 并给 --out 或 --in-place')
    else:
        if args.in_place:
            bak = args.doc + '.bak'
            shutil.copy2(args.doc, bak)
            out = args.doc
            print('原文件已备份: %s' % bak)
        else:
            out = args.out or (os.path.splitext(args.doc)[0] + '_fixed.docx')
        doc.save(out)
        print('已保存: %s' % out)

    print('\nREPORT_JSON ' + json_dump(summary))
    return 0


def json_dump(obj):
    import json
    return json.dumps(obj, ensure_ascii=False)


if __name__ == '__main__':
    sys.exit(main())
