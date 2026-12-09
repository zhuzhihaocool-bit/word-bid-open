# -*- coding: utf-8 -*-
"""
export_pdf_range.py — 只导出指定页码范围到 PDF（Word COM ExportAsFixedFormat From/To）

为什么需要：
  投标文件常见 80-300MB / 200-400 页，整本导 PDF 一次 30-60 秒、40MB+。
  改完一段内容要目检时，整本导是纯浪费。Word COM 的 ExportAsFixedFormat 支持
  Range=3 (wdExportFromTo) + From/To，只导目标页 —— 通常 0.3-1MB、几秒出结果。

用法：
  python export_pdf_range.py --doc 标书.docx --from 58 --to 60 --out part.pdf
  python export_pdf_range.py --doc 标书.docx --from 10 --to 16 --out part.pdf --render
  python export_pdf_range.py --doc 标书.docx --find 业绩5 --find 业绩7 --out-dir parts

参数：
  --doc      源 docx
  --from/--to  页码范围（1-based，含端点）
  --find     按文本定位页码（可多次），自动取"文本所在页"再导出
  --out      输出 PDF 路径（--find 模式可省，自动命名）
  --out-dir  --find 模式的输出目录，默认源同名 _parts
  --render   导出后把每页渲染成 PNG（便于直接目检）
  --dpi      渲染 DPI，默认 150
  --text     导出后打印每页首行文字摘要（默认 True）
"""
import argparse
import os
import sys

sys.stdout.reconfigure(encoding='utf-8')


def safe_export(doc, out, **kw):
    """Word 的 ExportAsFixedFormat 对超长中文输出路径会永久挂起（2026-12 实测）。

    实测同一个 419 页/109MB 的 docx：导到 C:\\temp\\t1.pdf 132KB 秒成；
    导到项目目录里 60+ 字符的中文长名就卡死，日志停在"打开 ok 页数=419"，
    既不抛异常也不返回，看起来像 Word 挂了。先导到短临时路径再 move 即可。
    """
    import tempfile
    import shutil
    import uuid
    out = os.path.abspath(out)
    d = os.path.dirname(out)
    if d and not os.path.isdir(d):
        os.makedirs(d, exist_ok=True)
    tmpdir = os.path.join(tempfile.gettempdir(), 'wb_pdf_export')
    os.makedirs(tmpdir, exist_ok=True)
    tmp = os.path.join(tmpdir, 'e_%s.pdf' % uuid.uuid4().hex[:8])
    kw.setdefault('ExportFormat', 17)
    kw.setdefault('OpenAfterExport', False)
    kw.setdefault('OptimizeFor', 0)
    kw.setdefault('Range', 3)
    kw.setdefault('Item', 0)
    kw.setdefault('IncludeDocProps', False)
    kw.setdefault('CreateBookmarks', 0)
    doc.ExportAsFixedFormat(OutputFileName=tmp, **kw)
    if os.path.exists(out):
        os.remove(out)
    shutil.move(tmp, out)
    return out


def get_page_of(doc, keyword):
    """用 Find 定位关键词所在页（1-based）；找不到返回 None"""
    rng = doc.Content
    f = rng.Find
    f.Text = keyword
    f.Forward = True
    f.Wrap = 0            # wdFindStop
    try:
        if f.Execute():
            return rng.Information(3)   # wdActiveEndPageNumber
    except Exception:
        return None
    return None


def _fallback_from_full_pdf(doc_path, a, total_hint=None):
    """大文件降级：复用已有整本 PDF，用 pymupdf 按页切。

    背景：79MB/557 页的投标文件走 Word COM Open 必报 RPC_E_CALL_REJECTED
    （-2147023170 '远程过程调用失败'），而小文件秒开。这是 COM 对大文档的
    固有弱点，不是脚本 bug。此时最优路径不是硬碰 COM，而是：
      1) 同目录已有同名 .pdf（交付时通常已导出）→ 直接切片，0 成本；
      2) 没有则走 convert_pdf 整本导一次（必要时才付这个代价）。
    """
    import glob

    import fitz

    stem = os.path.splitext(doc_path)[0]
    pdf_path = stem + '.pdf'

    if not os.path.exists(pdf_path):
        print('未找到同名 PDF，尝试整本导出（大文件较慢）...')
        try:
            import pythoncom
            import win32com.client as win32
            pythoncom.CoInitialize()
            w = win32.DispatchEx('Word.Application')
            w.Visible = False
            w.DisplayAlerts = 0
            w.Documents.Open(doc_path)
            w.ActiveDocument.SaveAs(pdf_path, FileFormat=17)
            w.ActiveDocument.Close(False)
            w.Quit()
        except Exception as e:
            print('ERROR 整本导出也失败: %s' % str(e)[:120])
            print('提示：请先用 word-bid:convert_pdf 手工导一次整本 PDF，再重跑本命令。')
            return 2

    full = fitz.open(pdf_path)
    total = full.page_count
    print('降级模式：基于 %s（%d 页）切片' % (os.path.basename(pdf_path), total))

    if a.find:
        base_dir = a.out_dir or os.path.join(os.path.dirname(doc_path), '_parts')
        os.makedirs(base_dir, exist_ok=True)
        jobs = []
        for kw in a.find:
            pg = None
            for i in range(total):
                if kw in full[i].get_text():
                    pg = i + 1
                    break
            if pg is None:
                print('  [!] 未定位: %s' % kw)
                continue
            safe = kw.replace('/', '_').replace('\\', '_')[:20]
            jobs.append((pg, pg, os.path.join(base_dir, '%s_p%d.pdf' % (safe, pg)), kw))
            print('  定位 %-12s → 第 %d 页' % (kw, pg))
    else:
        if not a.pfrom or not a.pto:
            print('ERROR 需要 --from/--to 或 --find')
            full.close()
            return 2
        out = os.path.abspath(a.out or '_part_%d-%d.pdf' % (a.pfrom, a.pto))
        jobs = [(a.pfrom, a.pto, out, '')]

    results = []
    for pfrom, pto, out, kw in jobs:
        out = os.path.abspath(out)
        os.makedirs(os.path.dirname(out), exist_ok=True)
        sub = fitz.open()
        sub.insert_pdf(full, from_page=pfrom - 1, to_page=pto - 1)
        sub.save(out)
        sub.close()
        print('切片 P%d-P%d → %s  %.2fMB' % (
            pfrom, pto, os.path.basename(out), os.path.getsize(out) / 1048576))
        results.append((out, pfrom, pto))
    full.close()

    _summarize(results, a)
    return 0


def _summarize(results, a):
    """导出后打印每页摘要，可选渲染 PNG"""
    try:
        import fitz
    except ImportError:
        return
    for out, pfrom, pto in results:
        pdf = fitz.open(out)
        if not a.no_text:
            print('\n--- %s ---' % os.path.basename(out))
            for i in range(pdf.page_count):
                t = pdf[i].get_text().strip().replace('\n', ' ')
                n_img = len(pdf[i].get_image_info())
                print('  p%-3d img=%d | %s' % (i + 1, n_img, t[:70]))
        if a.render:
            stem = os.path.splitext(out)[0]
            for i in range(pdf.page_count):
                png = '%s_p%d.png' % (stem, i + 1)
                pdf[i].get_pixmap(matrix=fitz.Matrix(a.dpi / 72, a.dpi / 72)).save(png)
                print('  渲染 → %s' % os.path.basename(png))
        pdf.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True)
    ap.add_argument('--from', dest='pfrom', type=int, default=0)
    ap.add_argument('--to', dest='pto', type=int, default=0)
    ap.add_argument('--find', action='append', default=[])
    ap.add_argument('--out', default='')
    ap.add_argument('--out-dir', default='')
    ap.add_argument('--render', action='store_true')
    ap.add_argument('--dpi', type=int, default=150)
    ap.add_argument('--no-text', action='store_true')
    a = ap.parse_args()

    doc_path = os.path.abspath(a.doc)
    if not os.path.exists(doc_path):
        print('ERROR 找不到文档: %s' % doc_path)
        return 2

    import time

    import pythoncom
    import win32com.client as win32

    pythoncom.CoInitialize()

    # DispatchEx 起独立实例：Dispatch 复用残留实例时常见 RPC_E_CALL_REJECTED /
    # "远程过程调用失败"，尤其是上一次 COM 异常退出之后。
    w = None
    d = None
    last_err = None
    for attempt in range(3):
        try:
            w = win32.DispatchEx('Word.Application')
            w.Visible = False
            w.DisplayAlerts = 0
            d = w.Documents.Open(doc_path)
            break
        except Exception as e:
            last_err = e
            print('  [重试 %d/3] COM 打开失败: %s' % (attempt + 1, str(e)[:80]))
            try:
                if w:
                    w.Quit()
            except Exception:
                pass
            import subprocess
            subprocess.run(['taskkill', '/F', '/IM', 'WINWORD.EXE'],
                           capture_output=True)
            time.sleep(2)
            pythoncom.CoUninitialize()
            pythoncom.CoInitialize()
    # ---- 大文件降级：COM 打不开（>60MB 常见 RPC 失败）时改用整本 PDF 切片 ----
    if d is None:
        return _fallback_from_full_pdf(doc_path, a, total_hint=None)

    total = d.ComputeStatistics(2)
    print('文档总页数: %d' % total)

    jobs = []
    if a.find:
        base_dir = a.out_dir or os.path.join(os.path.dirname(doc_path), '_parts')
        os.makedirs(base_dir, exist_ok=True)
        for kw in a.find:
            pg = get_page_of(d, kw)
            if pg is None:
                print('  [!] 未定位: %s' % kw)
                continue
            safe = kw.replace('/', '_').replace('\\', '_')[:20]
            out = os.path.join(base_dir, '%s_p%d.pdf' % (safe, pg))
            jobs.append((pg, pg, out, kw))
            print('  定位 %-12s → 第 %d 页' % (kw, pg))
    else:
        if not a.pfrom or not a.pto:
            print('ERROR 需要 --from/--to 或 --find')
            d.Close(False)
            w.Quit()
            return 2
        out = os.path.abspath(a.out or '_part_%d-%d.pdf' % (a.pfrom, a.pto))
        jobs.append((a.pfrom, a.pto, out, ''))

    results = []
    for pfrom, pto, out, kw in jobs:
        # 确保输出目录存在（Word 对不存在的目录报"目录名无效"）
        out_dir = os.path.dirname(os.path.abspath(out))
        if out_dir and not os.path.isdir(out_dir):
            os.makedirs(out_dir, exist_ok=True)
        out = os.path.abspath(out)
        # 超长中文路径会让 COM 导出永久挂起 → 内部先导临时短路径再 move
        safe_export(d, out, Range=3, From=pfrom, To=pto)
        size_mb = os.path.getsize(out) / 1048576
        print('导出 P%d-P%d (%d页) → %s  %.2fMB' % (
            pfrom, pto, pto - pfrom + 1, os.path.basename(out), size_mb))
        results.append((out, pfrom, pto))

    d.Close(False)
    w.Quit()

    try:
        import pythoncom
        pythoncom.CoUninitialize()
    except Exception:
        pass

    # 逐页摘要 + 可选渲染
    try:
        import fitz
    except ImportError:
        print('（未安装 pymupdf，跳过摘要与渲染）')
        return 0

    for out, pfrom, pto in results:
        pdf = fitz.open(out)
        if not a.no_text:
            print('\n--- %s ---' % os.path.basename(out))
            for i in range(pdf.page_count):
                t = pdf[i].get_text().strip().replace('\n', ' ')
                n_img = len(pdf[i].get_image_info())
                print('  p%-3d img=%d | %s' % (i + 1, n_img, t[:70]))
        if a.render:
            stem = os.path.splitext(out)[0]
            for i in range(pdf.page_count):
                png = '%s_p%d.png' % (stem, i + 1)
                pdf[i].get_pixmap(matrix=fitz.Matrix(a.dpi / 72, a.dpi / 72)).save(png)
                print('  渲染 → %s' % os.path.basename(png))
        pdf.close()
    return 0


if __name__ == '__main__':
    sys.exit(main())
