#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
paginate_docx.py — 真实页码实测 / 目录定稿 / 页码标记回填 / 导 PDF（双引擎）
================================================================================
python-docx 没有排版引擎，算不出页码，所以「评分索引表」的页码列一旦手填就是估数。
实测教训：69 页的标书索引表写 P11/P13/P15，真实页码是 P19/P56/P68 —— 评委照索引
翻不到内容，而评分索引表本身通常就计分。

本脚本走 COM 拿**真实页码**，把生成方预埋的 `{{章节号}}` 标记替换成 `P<页码>`。

引擎选择（2026-10-21 双引擎改造）
--------------------------------
原 wps_paginate.py 硬编码 `Kwps.Application`，在只装 MS Word 的机器上直接报
`0x80040154 没有注册类`。本版按 **Word.Application → Kwps.Application** 顺序探测，
用一个跑一个，两边 API 同构（Information(1) / TablesOfContents / ExportAsFixedFormat）。

标记约定（与 bid_helpers.page_marker 一致）
------------------------------------------
    评分索引表「页码」列填 `{{11.1}}`        → 回填后为 `P19`
    需要区间写            `{{11.1}}-{{11.2}}` → 回填后为 `P19-P27`
    想带说明写            `{{11.1}} 业绩材料` → 回填后为 `P19 业绩材料`

**执行顺序很重要**：目录若在页码回填之后才插入，会把正文整体后移，回填的页码立刻
作废。所以本脚本在同一次 COM 会话里先定稿目录、再测页码、最后回填。

用法：
    python paginate_docx.py 投标文件.docx
    python paginate_docx.py 投标文件.docx --toc
    python paginate_docx.py 投标文件.docx --toc --pdf
    python paginate_docx.py 投标文件.docx --report 页码报告.json
    python paginate_docx.py 投标文件.docx --check-markers   # 不开 COM，只查残留标记
    python paginate_docx.py --selftest

退出码：0 成功；1 有未解析标记（回填已完成，但需人工处理）；
        2 执行失败（两个引擎都不可用 / COM 报错）。
"""
import argparse
import io
import json
import os
import re
import subprocess
import sys
import tempfile

# 中文输出编码兜底。必须幂等：重复包装 sys.stdout 时，前一个 TextIOWrapper
# 被 GC 会关掉底层 buffer，导致后续 print 抛 "I/O operation on closed file"。
if 'PYTHONIOENCODING' not in os.environ:
    try:
        if not (isinstance(sys.stdout, io.TextIOWrapper)
                and (sys.stdout.encoding or '').lower().startswith('utf-8')):
            sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    except Exception:
        pass


# --------------------------------------------------------------------------
# 页码标记工具（与生成侧共用同一套约定）
# --------------------------------------------------------------------------
MARKER_RE = re.compile(r'\{\{([^{}]+)\}\}')


def page_marker(section_no):
    """返回页码标记。section_no 填正文里的章节号，如 '11.1' 或 '一'。"""
    return '{{%s}}' % str(section_no).strip()


def page_marker_range(start_no, end_no):
    """区间标记，回填后形如 'P19-P27'。"""
    return '%s-%s' % (page_marker(start_no), page_marker(end_no))


def find_markers(text):
    """列出文本里所有标记的键名。"""
    return [m.group(1).strip() for m in MARKER_RE.finditer(text or '')]


def scan_markers_in_docx(path):
    """只读扫描 docx（段落 + 表格），返回 [(位置描述, 标记键)]。

    不开 COM、不改文件，用于交付前快查残留占位符。
    """
    from docx import Document
    hits = []
    doc = Document(path)
    for i, p in enumerate(doc.paragraphs):
        for key in find_markers(p.text):
            hits.append(('段落#%d' % i, key))
    for ti, tbl in enumerate(doc.tables):
        for ri, row in enumerate(tbl.rows):
            for ci, cell in enumerate(row.cells):
                for key in find_markers(cell.text):
                    hits.append(('表%d[%d,%d]' % (ti, ri, ci), key))
    return hits


# --------------------------------------------------------------------------
# 内嵌 PowerShell：一次 COM 会话内完成「定稿目录 → 测真实页码 → 回填标记 → 导 PDF」
#
# 必须照抄的坑（源自实测）：
#   1. 引擎不写死：按 -ProgIds 顺序探测，Word.Application 优先，WPS 兜底。
#      只装 MS Word 的机器上 Kwps.Application 会抛 0x80040154（没有注册类）。
#   2. PS 5.1 读无 BOM 的 UTF-8 会按 GBK 解码 → 中文路径/文字全乱，
#      所以本脚本写 .ps1 时必须 encoding='utf-8-sig'。
#   3. WriteAllText(..., UTF8) 会写 BOM → 读回 JSON 也要用 utf-8-sig。
#   4. $created 标记只关自己新建的实例，不碰用户已开的 Word/WPS 窗口。
# --------------------------------------------------------------------------
_PAGINATE_PS1 = r'''param(
  [string]$DocPath,[string]$OutJson,
  [int]$DoToc=0,[string]$TocAnchor='',
  [int]$DoPdf=0,[string]$PdfPath='',
  [int]$ExcludeBefore=0,[string]$ProgIds='Word.Application|Kwps.Application'
)
$ErrorActionPreference='Stop'

# ---------- 0. 引擎探测：用一个能起来的，并记录实际引擎 ----------
$w=$null; $created=$false; $engine=''
foreach ($prog in ($ProgIds -split '\|')) {
  if ([string]::IsNullOrWhiteSpace($prog)) { continue }
  $prog=$prog.Trim()
  try { $w=[System.Runtime.InteropServices.Marshal]::GetActiveObject($prog); $engine=$prog; break } catch {}
  try { $w=New-Object -ComObject $prog; $created=$true; $engine=$prog; break } catch {}
}
if ($null -eq $w) {
  $err=@{ error='NO_COM_ENGINE'; message=('以下 COM 引擎均不可用：' + $ProgIds); notes=@() }
  [System.IO.File]::WriteAllText($OutJson, ($err | ConvertTo-Json -Compress -Depth 6), [System.Text.Encoding]::UTF8)
  exit 3
}

try { $w.Visible=$false } catch {}
try { $w.DisplayAlerts=0 } catch {}

# 目标文档若已在编辑器中打开，复用该窗口，避免开出只读副本
$doc=$null
$openedByMe=$false
foreach ($d in $w.Documents) { if ($d.FullName -eq $DocPath) { $doc=$d; break } }
if ($null -eq $doc) { $doc=$w.Documents.Open($DocPath,$false,$false); $openedByMe=$true }

$notes=@()
$tocAdded=$false

# ---------- 1. 目录先定稿（否则正文页码会后移，回填结果作废）----------
$tocCount=0
try { $tocCount=[int]$doc.TablesOfContents.Count } catch {}
if ($DoToc -eq 1) {
  if ($tocCount -gt 0) {
    try { $doc.TablesOfContents.Item(1).Update() | Out-Null; $notes+='已更新既有目录' }
    catch { $notes+=('更新目录失败: ' + $_.Exception.Message) }
  } else {
    $anchor=$null
    if (-not [string]::IsNullOrWhiteSpace($TocAnchor)) {
      foreach ($p in $doc.Paragraphs) {
        $t=($p.Range.Text -replace "`r","" -replace "`n","" -replace "\x07","").Trim()
        if ($t -like ('*' + $TocAnchor + '*')) { $anchor=$p; break }
      }
      if ($null -eq $anchor) { $notes+=('未找到目录锚点：' + $TocAnchor + '，改用文首') }
    }
    if ($null -eq $anchor -and $doc.Paragraphs.Count -gt 0) { $anchor=$doc.Paragraphs.Item(1) }
    if ($null -ne $anchor) {
      $rng=$anchor.Range
      try { $rng.Collapse(1) | Out-Null } catch {}   # wdCollapseStart
      try {
        # 参数顺序：Range,UseHeadingStyles,Upper,Lower,UseFields,TableID,
        #           RightAlignPageNumbers,IncludePageNumbers,AddedStyles,
        #           UseHyperlinks,HidePageNumbersInWeb,UseOutlineLevels
        $doc.TablesOfContents.Add($rng,$true,1,3,$false,"",$true,$true,"",$true,$false,$true) | Out-Null
        $tocAdded=$true
        $notes+='已新建目录'
      } catch { $notes+=('新建目录失败: ' + $_.Exception.Message) }
    }
  }
}

# 刷新域并重新分页，保证后面读到的页码是最终版式
try { $doc.Fields.Update() | Out-Null } catch {}
try { $doc.Repaginate() | Out-Null } catch {}
if ($tocAdded -or $tocCount -gt 0) {
  try { $doc.TablesOfContents.Item(1).Update() | Out-Null } catch {}
  try { $doc.Repaginate() | Out-Null } catch {}
}

# ---------- 2. 扫描标题段落，取真实页码 ----------
# 不能只按「标题样式」筛选 —— 很多标书的 add_h() 是手工加粗黑体，根本没套内置
# 标题样式。所以按**文本序号**识别，样式只用来排除目录条目。
$pages=[System.Collections.Hashtable]::new()
foreach ($p in $doc.Paragraphs) {
  $st=''
  try { $st=[string]$p.Range.ParagraphStyle.NameLocal } catch {}
  # 目录条目本身也长成「一、授权委托书」，必须排除，否则会把目录页当成正文页
  if ($st -match 'TOC|目录') { continue }
  $t=($p.Range.Text -replace "`r","" -replace "`n","" -replace "\x07","").Trim()
  if ([string]::IsNullOrWhiteSpace($t)) { continue }
  $key=''
  if ($t -match '^([一二三四五六七八九十]+)、') { $key=$Matches[1] }
  elseif ($t -match '^(\d+(?:\.\d+)+)[\s、．.]') { $key=$Matches[1] }
  if ($key -eq '') { continue }
  # Information(1)=wdActiveEndAdjustedPageNumber：页面上**显示**的页码，
  # 与评委翻到的页码一致。不能用 Information(3)=wdActiveEndPageNumber：
  # 那是绝对页序，封面/目录不编号时会比显示页码大（实测差 2 页）。
  $pg=[int]$p.Range.Information(1)
  if ($pg -le $ExcludeBefore) { continue }
  if (-not $pages.ContainsKey($key)) { $pages[$key]=$pg }   # 首次命中即该节起点
}

# ---------- 3. 把 {{章节号}} 标记替换为真实页码 ----------
$resolved=@()
$unresolved=@()
foreach ($k in @($pages.Keys)) {
  $find='{{' + $k + '}}'
  $rep='P' + $pages[$k]
  $f=$doc.Content.Find
  $f.ClearFormatting()
  $f.Replacement.ClearFormatting()
  $f.Forward=$true
  $f.Wrap=1                                  # wdFindContinue
  $f.MatchWildcards=$false
  # Execute(FindText,MatchCase,MatchWholeWord,MatchWildcards,MatchSoundsLike,
  #         MatchAllWordForms,Forward,Wrap,Format,ReplaceWith,Replace)
  $ok=$f.Execute($find,$false,$false,$false,$false,$false,$true,1,$false,$rep,2)
  if ($ok) { $resolved+=[pscustomobject]@{ key=$k; page=[int]$pages[$k]; marker=$find } }
}

# 回填后仍残留的标记 = 生成方写了标记但正文里找不到对应标题
# 注意：这里**不能**用 Find.Execute 循环找 '{{' —— Wrap=wdFindContinue 且不替换时，
# 每次 Execute 都从头命中同一处，会死循环把 Word 挂死（原版 wps_paginate.py 的坑，
# 只在"有残留"这条最需要它的路径上触发）。改为直接扫段落文本，确定性且不会卡。
foreach ($p in $doc.Paragraphs) {
  $t=($p.Range.Text -replace "`r","" -replace "`n","" -replace "\x07","").Trim()
  if ($t -match '\{\{') {
    if ($t.Length -gt 40) { $t=$t.Substring(0,40) }
    if ($unresolved -notcontains $t) { $unresolved+=$t }
  }
}
foreach ($tbl in $doc.Tables) {
  $tt=($tbl.Range.Text -replace "`r","" -replace "`n","" -replace "\x07","").Trim()
  if ($tt -match '\{\{') {
    if ($tt.Length -gt 40) { $tt=$tt.Substring(0,40) }
    $label=('[表格残留] ' + $tt)
    if ($unresolved -notcontains $label) { $unresolved+=$label }
  }
}

# 总页数：必须在 Save / 导 PDF **之前**取，且用 max(文档页数, 已测标题最大页) 兜底。
# 实测教训：TOC 插入后若在 ExportAsFixedFormat 之后再调 ComputeStatistics，
# 会返回 1（陈旧值），而 PDF 实际 6 页 —— 报告页数比正文还小，一眼假。
$total=0
try { $total=[int]$doc.Content.Information(4) } catch {}      # wdNumberOfPagesInDocument
if ($total -le 0) { try { $total=[int]$doc.ComputeStatistics(2) } catch {} }  # wdStatisticPages
$maxHeading=0
foreach ($k in @($pages.Keys)) { if ([int]$pages[$k] -gt $maxHeading) { $maxHeading=[int]$pages[$k] } }
if ($total -lt $maxHeading) { $total=$maxHeading }

# ---------- 4. 保存（必须先保存，导出的 PDF 才是回填后的版本）----------
$doc.Save()
$pdfOut=''
if ($DoPdf -eq 1 -and -not [string]::IsNullOrWhiteSpace($PdfPath)) {
  try { $doc.ExportAsFixedFormat($PdfPath,17); $pdfOut=$PdfPath }
  catch { $notes+=('导出PDF失败: ' + $_.Exception.Message) }
}

# ---------- 5. 收尾：自己开的文档要关掉，否则 Word 进程残留、文件被锁 ----------
if ($openedByMe) { try { $doc.Close(0) | Out-Null } catch {} }   # wdDoNotSaveChanges
if ($created) { try { $w.Quit() } catch {} }
try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null } catch {}
try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null } catch {}
try { [GC]::Collect() } catch {}

$headingPairs=@()
foreach ($k in @($pages.Keys)) { $headingPairs+=[pscustomobject]@{ key=$k; page=[int]$pages[$k] } }
$payload=@{
  engine=$engine
  totalPages=$total
  headings=$headingPairs
  resolved=$resolved
  unresolved=$unresolved
  tocAdded=$tocAdded
  tocCount=($tocCount + $(if($tocAdded){1}else{0}))
  pdfPath=$pdfOut
  notes=$notes
}
[System.IO.File]::WriteAllText($OutJson, ($payload | ConvertTo-Json -Compress -Depth 6), [System.Text.Encoding]::UTF8)
'''


def run_paginate(doc_path, do_toc=False, toc_anchor='', do_pdf=False, pdf_path='',
                 exclude_before=0, prog_ids='Word.Application|Kwps.Application',
                 timeout=900):
    """在同一次 COM 会话里定稿目录、测真实页码、回填标记、导 PDF。

    返回结果 dict；失败抛 RuntimeError。timeout 防 Word 弹窗时无限期挂死。
    """
    tmp = tempfile.mkdtemp(prefix='bidpaginate_')
    ps1 = os.path.join(tmp, 'paginate.ps1')
    outj = os.path.join(tmp, 'out.json')
    # PS 5.1 读无 BOM 的 UTF-8 会按 GBK 解码，中文路径全乱 → 必须 utf-8-sig
    with io.open(ps1, 'w', encoding='utf-8-sig', newline='\r\n') as fh:
        fh.write(_PAGINATE_PS1)
    try:
        r = subprocess.run(
            ['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps1,
             '-DocPath', doc_path,
             '-OutJson', outj,
             '-DoToc', '1' if do_toc else '0',
             '-TocAnchor', toc_anchor or '',
             '-DoPdf', '1' if do_pdf else '0',
             '-PdfPath', pdf_path or '',
             '-ExcludeBefore', str(int(exclude_before)),
             '-ProgIds', prog_ids],
            capture_output=True, text=True, encoding='utf-8', errors='replace',
            timeout=timeout)
    except subprocess.TimeoutExpired:
        raise RuntimeError('页码回填超时（%d 秒）：Word/WPS 可能弹了对话框（只读副本、恢复窗格等）。'
                           '请先关闭所有 Word 窗口与残留 WINWORD.EXE 进程后重试。' % timeout)
    if not os.path.exists(outj):
        raise RuntimeError('页码回填失败（两个引擎均未产出结果）：'
                           + ((r.stderr or r.stdout or '')[:400]).strip())
    # WriteAllText(..., UTF8) 会写 BOM，必须用 utf-8-sig 读
    with io.open(outj, encoding='utf-8-sig') as fh:
        res = json.load(fh)
    if res.get('error') == 'NO_COM_ENGINE':
        raise RuntimeError(res.get('message') or '没有可用的 COM 引擎')
    return res


def _selftest():
    ok = True

    def chk(name, got, want):
        nonlocal ok
        if got != want:
            ok = False
            print('  [x] %s: 得到 %r，期望 %r' % (name, got, want))
        else:
            print('  [v] %s' % name)

    print('页码标记：')
    chk('page_marker("11.1")', page_marker('11.1'), '{{11.1}}')
    chk('区间标记', page_marker_range('11.1', '11.2'), '{{11.1}}-{{11.2}}')
    chk('解析标记', find_markers('{{11.1}} 业绩材料'), ['11.1'])
    chk('解析区间', find_markers('{{11.1}}-{{11.2}}'), ['11.1', '11.2'])
    chk('无标记', find_markers('普通正文'), [])
    print()
    print('全部通过' if ok else '存在失败项')
    return 0 if ok else 1


def main():
    ap = argparse.ArgumentParser(
        description='投标文件真实页码回填（Word/WPS COM 双引擎）',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__.split('用法：')[-1].strip())
    ap.add_argument('docx', nargs='?', help='投标文件 .docx 路径')
    ap.add_argument('--toc', action='store_true',
                    help='同时生成/更新目录（必须在回填前完成，故放在同一次会话内）')
    ap.add_argument('--toc-anchor', default='',
                    help='目录插入位置：正文中第一个包含该文字的段落之前（默认文首）')
    ap.add_argument('--pdf', action='store_true', help='回填后导出 PDF（正副本用）')
    ap.add_argument('--pdf-path', default='', help='PDF 输出路径（默认与 docx 同目录同名）')
    ap.add_argument('--exclude-before', type=int, default=0,
                    help='丢弃页码 <= 该值的命中（用于跳过封面/目录页）')
    ap.add_argument('--report', default='', help='把完整结果写成 JSON 报告的路径')
    ap.add_argument('--engine', default='Word.Application|Kwps.Application',
                    help='COM 引擎探测顺序，用 | 分隔（默认 Word 优先、WPS 兜底）')
    ap.add_argument('--check-markers', action='store_true',
                    help='只读扫描 docx 里的 {{...}} 残留标记，不开 COM、不改文件')
    ap.add_argument('--selftest', action='store_true', help='跑内置自测')
    args = ap.parse_args()

    if args.selftest:
        return _selftest()
    if not args.docx:
        ap.print_help()
        return 2

    doc = os.path.abspath(args.docx)
    if not os.path.exists(doc):
        print('[错误] 文件不存在：%s' % doc)
        return 2

    if args.check_markers:
        try:
            hits = scan_markers_in_docx(doc)
        except Exception as e:
            print('[错误] 读取 docx 失败：%s' % e)
            return 2
        if not hits:
            print('未发现残留标记。')
            return 0
        print('[!] 发现 %d 处未回填标记（交付前必须处理，不得留占位符交标）：' % len(hits))
        for where, key in hits:
            print('  %-16s {{%s}}' % (where, key))
        return 1

    pdf_path = args.pdf_path
    if args.pdf and not pdf_path:
        pdf_path = os.path.splitext(doc)[0] + '.pdf'

    print('文档：%s' % doc)
    try:
        res = run_paginate(doc, do_toc=args.toc, toc_anchor=args.toc_anchor,
                           do_pdf=args.pdf, pdf_path=pdf_path,
                           exclude_before=args.exclude_before,
                           prog_ids=args.engine)
    except RuntimeError as e:
        print('[错误] %s' % e)
        return 2

    print('引擎：%s　总页数：%s' % (res.get('engine') or '?', res.get('totalPages')))
    for n in res.get('notes') or []:
        print('  [提示] %s' % n)

    resolved = res.get('resolved') or []
    print()
    print('已回填页码 %d 处：' % len(resolved))
    for h in resolved:
        print('  %s → P%s' % (h['marker'], h['page']))

    headings = sorted(res.get('headings') or [], key=lambda h: h['page'])
    if headings:
        print()
        print('实测标题页码（共 %d 节）：' % len(headings))
        for h in headings:
            print('  %6s → P%s' % (h['key'], h['page']))

    unresolved = res.get('unresolved') or []
    if unresolved:
        print()
        print('[x] 有 %d 处标记未解析 —— 生成方写了 {{章节号}} 但正文找不到对应标题：'
              % len(unresolved))
        for u in unresolved:
            print('  {{...}} 残留于：%s' % u)
        print('  这些位置必须人工处理：要么补正章节号，要么说明该节确实不存在。'
              '不得留着占位符交标。')

    if res.get('pdfPath'):
        print()
        print('PDF 已导出：%s' % res['pdfPath'])

    if args.report:
        with io.open(args.report, 'w', encoding='utf-8') as fh:
            json.dump(res, fh, ensure_ascii=False, indent=2)
        print('报告已写入：%s' % args.report)

    return 1 if unresolved else 0


if __name__ == '__main__':
    sys.exit(main())
