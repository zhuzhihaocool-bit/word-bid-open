# -*- coding: utf-8 -*-
"""
batch_convert_pdf.py — 批量把 docx 转 PDF（win32com / Word COM）

背景（2026-10 教训）：
  - PowerShell 工具直调 Word COM 在批量循环中曾异常退出（exit 1 无输出），
    改用 venv python + win32com.client 逐份转换稳定成功。
  - 本脚本必须用 **venv python** 运行（win32com 在 venv default 中已装）:
    <你的用户名>/.workbuddy/binaries/python/envs/default/Scripts/python.exe

用法:
  # 转整个目录下的 *.docx（默认只转未转过的？不：默认全覆盖，--skip-existing 可跳过已有PDF）
  python batch_convert_pdf.py --dir "<文件夹>" [--pattern "*.docx"] [--skip-existing] [--pages]

  # 转指定文件列表
  python batch_convert_pdf.py --files a.docx b.docx c.docx

输出：与源文件同目录同名 .pdf；打印每份页数（--pages 时）与汇总。
校验：转换后建议用 pymupdf 逐份打开验页数与关键内容（本脚本不做内容校验）。

要点:
  - Documents.Open(path, ReadOnly=True) 防锁文件; ExportAsFixedFormat(pdf, 17) 17=wdExportFormatPDF
  - 转换前自动关闭 Word 实例残留（DispatchEx 新实例，用完 Quit）
  - 文件被占用/路径含中文均正常，无需转码
"""
import argparse
import glob
import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")


def safe_export(doc, out, **kw):
    """Word 的 ExportAsFixedFormat 对超长中文输出路径会永久挂起（2026-12 实测）。

    同一个 docx：导到 C:\\temp\\t.pdf 几秒成功；导到项目目录里 60+ 字符的中文
    文件名就卡死到超时，日志停在"打开 ok 页数=419"，既无异常也不返回。
    统一先导到短临时路径，再 shutil.move 到目标（move 是文件系统操作，不受影响）。
    """
    import tempfile, shutil, uuid
    out = os.path.abspath(out)
    d = os.path.dirname(out)
    if d and not os.path.isdir(d):
        os.makedirs(d, exist_ok=True)
    tmpdir = os.path.join(tempfile.gettempdir(), "wb_pdf_export")
    os.makedirs(tmpdir, exist_ok=True)
    tmp = os.path.join(tmpdir, "e_%s.pdf" % uuid.uuid4().hex[:8])
    kw.setdefault("ExportFormat", 17)
    doc.ExportAsFixedFormat(OutputFileName=tmp, **kw)
    if os.path.exists(out):
        os.remove(out)
    shutil.move(tmp, out)
    return out


def convert(files, skip_existing=False, want_pages=False):
    import win32com.client
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    ok = fail = skip = 0
    try:
        for src in files:
            src = os.path.abspath(src)
            if not os.path.exists(src):
                print("[MISS] %s" % src)
                fail += 1
                continue
            pdf = os.path.splitext(src)[0] + ".pdf"
            if skip_existing and os.path.exists(pdf):
                print("[SKIP] 已有PDF: %s" % os.path.basename(pdf))
                skip += 1
                continue
            try:
                d = word.Documents.Open(src, ReadOnly=True)
                pages = d.ComputeStatistics(2)  # wdStatisticPages
                safe_export(d, pdf)
                d.Close(False)
                msg = "[OK] %s -> %d pages" % (os.path.basename(src), pages)
                print(msg)
                ok += 1
            except Exception as e:
                print("[FAIL] %s: %r" % (os.path.basename(src), e))
                fail += 1
    finally:
        word.Quit()
    print("=== 汇总: %d 成功 / %d 跳过 / %d 失败 ===" % (ok, skip, fail))
    return 0 if fail == 0 else 2


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", help="目录（转其中所有 docx）")
    ap.add_argument("--pattern", default="*.docx")
    ap.add_argument("--files", nargs="*", help="显式文件列表")
    ap.add_argument("--skip-existing", action="store_true", help="同名PDF已存在则跳过")
    ap.add_argument("--pages", action="store_true", help="打印页数（默认也打印）")
    a = ap.parse_args()

    if a.files:
        files = sorted(a.files)
    elif a.dir:
        files = sorted(glob.glob(os.path.join(a.dir, a.pattern)))
        files = [f for f in files if not os.path.basename(f).startswith("~$")]
    else:
        print("[FAIL] 需要 --dir 或 --files")
        return 2
    if not files:
        print("[FAIL] 未找到任何 docx")
        return 2
    print("待转换 %d 个文件" % len(files))
    return convert(files, a.skip_existing, a.pages)


if __name__ == "__main__":
    sys.exit(main())
