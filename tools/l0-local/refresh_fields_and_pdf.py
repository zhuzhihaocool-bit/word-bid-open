# -*- coding: utf-8 -*-
"""
refresh_fields_and_pdf.py — 大文档刷域 + 导 PDF（抗 COM 崩溃版）

背景（2026-11-10 某集团单位 39MB/191页 实测）：
  大文档连续 COM 调用必崩：
    - d.Save()            → com_error "命令失败"
    - d.ComputeStatistics → RPC_E_CALL_REJECTED "远程过程调用失败"
  根因是前一次调用状态未释放、Word 忙时拒接新呼叫。
  本脚本按"一次进程只做一件事"编排，并可分解为多个子步骤独立执行。

用法:
  # 一把梭（内部已在关键点 sleep 释放）
  python refresh_fields_and_pdf.py --doc a.docx --pdf a.pdf

  # 分步（最稳，推荐大文档）
  python refresh_fields_and_pdf.py --doc a.docx --step fields
  python refresh_fields_and_pdf.py --doc a.docx --step fields --pdf a.pdf

  # 清残留进程与锁文件
  python refresh_fields_and_pdf.py --clean --doc a.docx

要点:
  - 刷域必须两轮（Repaginate → Fields.Update ×2），否则 PAGEREF 拿到旧分页
  - 目录字体统一为仿宋_GB2312 12pt（Word 刷域后恒回宋体，须显式覆盖）
  - 每步 DispatchEx 独立实例 + Quit + sleep，避免 RPC_E_CALL_REJECTED
  - 锁文件 ~$xxx.docx 与残留 WINWORD.EXE 会导致保存失败，--clean 先清
"""
import argparse
import glob
import os
import subprocess
import sys
import time

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")

CN_FONT = "仿宋_GB2312"


def clean_stale(doc=None):
    """清理残留 WINWORD 进程与 ~$ 锁文件。"""
    killed = 0
    try:
        out = subprocess.run(["tasklist"], capture_output=True, text=True,
                             encoding="utf-8", errors="ignore").stdout
        if "WINWORD" in out.upper():
            subprocess.run(["taskkill", "/F", "/IM", "WINWORD.EXE"],
                           capture_output=True)
            killed = 1
            time.sleep(2.0)
    except Exception as e:
        print("[WARN] tasklist/taskkill 失败: %r" % (e,))

    removed = []
    if doc:
        d = os.path.dirname(os.path.abspath(doc))
        for f in glob.glob(os.path.join(d, "~$*.docx")):
            try:
                os.remove(f)
                removed.append(os.path.basename(f))
            except Exception:
                pass
    print("[CLEAN] killed_winword=%d removed_locks=%s" % (killed, removed))
    return killed, removed


def open_word():
    import win32com.client
    app = win32com.client.DispatchEx("Word.Application")
    app.Visible = False
    app.DisplayAlerts = 0
    return app


def step_fields(doc, export_pdf=None, toc_font_size=12, max_retry=2):
    """刷目录域 + 统一目录字体 + 可选导 PDF。失败自动重试（重开实例）。"""
    doc = os.path.abspath(doc)
    last = None
    for attempt in range(1, max_retry + 1):
        app = None
        d = None
        try:
            app = open_word()
            d = app.Documents.Open(doc, False, False)

            # 第一轮
            for i in range(1, d.TablesOfContents.Count + 1):
                d.TablesOfContents(i).Update()
            d.Fields.Update()
            d.Repaginate()
            time.sleep(1.0)
            # 第二轮（PAGEREF 需要二次分页后才准）
            d.Fields.Update()
            d.Repaginate()
            time.sleep(0.6)

            # 目录字体统一（Word 刷域后恒回宋体）
            for i in range(1, d.TablesOfContents.Count + 1):
                rng = d.TablesOfContents(i).Range
                rng.Font.NameFarEast = CN_FONT
                rng.Font.Name = CN_FONT
                rng.Font.Size = toc_font_size
                rng.Font.Bold = False

            try:
                pages = d.ComputeStatistics(2)
            except Exception as e:
                pages = "?"
                print("[WARN] ComputeStatistics 失败: %r" % (e,))

            d.Save()
            print("[OK] fields refreshed, pages=%s (attempt %d)" % (pages, attempt))

            if export_pdf:
                export_pdf = os.path.abspath(export_pdf)
                # 超长中文输出路径会让 COM 的 PDF 保存永久挂起（2026-12 实测），
                # 先存到短临时路径再 move。
                import tempfile
                import shutil
                import uuid
                _tmpdir = os.path.join(tempfile.gettempdir(), "wb_pdf_export")
                os.makedirs(_tmpdir, exist_ok=True)
                _tmp = os.path.join(_tmpdir, "e_%s.pdf" % uuid.uuid4().hex[:8])
                d.SaveAs2(_tmp, FileFormat=17)
                _outdir = os.path.dirname(export_pdf)
                if _outdir and not os.path.isdir(_outdir):
                    os.makedirs(_outdir, exist_ok=True)
                if os.path.exists(export_pdf):
                    os.remove(export_pdf)
                shutil.move(_tmp, export_pdf)
                print("[OK] pdf exported: %s (%d bytes)"
                      % (export_pdf, os.path.getsize(export_pdf)))
            return {"pages": pages, "attempt": attempt, "pdf": export_pdf}

        except Exception as e:
            last = e
            print("[FAIL attempt %d] %r" % (attempt, e))
        finally:
            try:
                if d is not None:
                    d.Close(False)
            except Exception:
                pass
            try:
                if app is not None:
                    app.Quit()
            except Exception:
                pass
            time.sleep(2.5)

    raise RuntimeError("刷域失败（已重试 %d 次）: %r" % (max_retry, last))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--pdf", default="")
    ap.add_argument("--step", default="all", choices=["all", "fields"])
    ap.add_argument("--clean", action="store_true", help="先清残留进程与锁文件")
    ap.add_argument("--toc-size", type=int, default=12)
    a = ap.parse_args()

    if not os.path.exists(a.doc):
        print("[FAIL] 文件不存在: %s" % a.doc)
        return 2

    if a.clean:
        clean_stale(a.doc)

    print("[INFO] doc = %.1f MB" % (os.path.getsize(a.doc) / 1024 / 1024))
    try:
        step_fields(a.doc, a.pdf or None, a.toc_size)
        return 0
    except Exception as e:
        print("[FAIL] %r" % (e,))
        return 2


if __name__ == "__main__":
    sys.exit(main())
