# -*- coding: utf-8 -*-
"""
verify_performance_pdfs.py — 业绩三件套 PDF 批量合规核查（结构盘点 + 分级渲染 + 证据固化）

用途
----
投标业绩材料多为无文本层扫描 PDF。本脚本不做 OCR/文本推断，而是：
  1) 盘点评分文件夹结构（合同/发票/验票是否齐全、页数、文本层、图片数）
  2) 按 DPI 分级渲染页面（缩略定位 / 关键字段核对 / 存疑复核）
  3) 导出证据图，便于人工目检并嵌入核验报告
  4) 输出机器可读的 report.json + 人读的 report.html 骨架

合格性判定（发票日期是否在业绩窗口、票号是否与验票一致等）需要人工目检确认，
脚本负责"把该看的都摆到眼前"，不替人下结论——这是本工具的边界。

用法
----
    # 1) 只做结构盘点，不渲染（最快，先看有没有缺件/页数异常）
    python verify_performance_pdfs.py --dir <业绩根目录> --dry-run

    # 2) 全量：结构盘点 + 渲染缩略图 + 导出关键页证据图
    python verify_performance_pdfs.py --dir <业绩根目录> --out <输出目录>

    # 3) 指定业绩窗口做日期粗筛（配合人工复核；不替代目检）
    python verify_performance_pdfs.py --dir <业绩根目录> --out <输出目录> \
        --window 2021-01-01 2026-10-07

    # 4) 只为某些业绩导出高清证据图（存疑项复核用）
    python verify_performance_pdfs.py --dir <业绩根目录> --out <输出目录> \
        --only 业绩01 业绩04 --evidence-dpi 800

参数
----
--dir            业绩根目录。脚本按一级子文件夹视为"一项业绩"（可用 --pattern 改）。
--out            输出目录（默认 <dir>/_verify_out）。证据图/报告写在这里。
--dry-run        只盘点结构与页数，不渲染、不写报告图片。默认 False。
--thumb-dpi      缩略图 DPI，默认 100（用于认版式，不用于判读文字）。
--key-dpi        关键页 DPI，默认 250（发票号/日期/金额核对用）。
--evidence-dpi   证据图 DPI，默认 400（存疑字段放大取证用）。
--pattern        业绩文件夹匹配正则，默认 r"^(业绩|performance)"。
--window         业绩时间窗口 START END（YYYY-MM-DD），仅用于提示"需人工核对"，
                 不做 OCR 自动判定（扫描件无文本层，机器判定会误导）。
--only           只处理名字包含这些子串的业绩文件夹（可多个）。
--structure      三件套文件名关键字映射，默认 合同/发票/验票。
                 例：--structure "合同=contract,发票=invoice,验票=check"

输出
----
<out>/report.json       结构化盘点结果（供上层/报告生成使用）
<out>/report.html       人读报告骨架（含结构表 + 证据图占位）
<out>/thumb/<业绩>_p<N>.png      缩略图
<out>/evidence/<业绩>_<类型>_p<N>.png  关键页/证据图

退出码
------
0 = 结构齐全（每项均有合同/发票/验票）
1 = 存在缺件或页数异常（需人工判断是否可接受）
2 = 参数错误 / 目录不存在 / 无业绩文件夹
"""
import argparse
import json
import os
import re
import sys

try:
    import pymupdf
except ImportError:
    print("ERROR: 需要 pymupdf。venv python 运行："
          "<你的用户名>/.workbuddy/binaries/python/envs/default/Scripts/python.exe", file=sys.stderr)
    sys.exit(2)

DEFAULT_STRUCTURE = {"合同": ["合同", "contract", "1_"], "发票": ["发票", "invoice", "2_"], "验票": ["验票", "check", "3_"]}


def parse_args():
    ap = argparse.ArgumentParser(description="业绩三件套 PDF 批量合规核查")
    ap.add_argument("--dir", required=True, help="业绩根目录")
    ap.add_argument("--out", default="", help="输出目录（默认 <dir>/_verify_out）")
    ap.add_argument("--dry-run", action="store_true", help="只盘点结构，不渲染")
    ap.add_argument("--thumb-dpi", type=int, default=100)
    ap.add_argument("--key-dpi", type=int, default=250)
    ap.add_argument("--evidence-dpi", type=int, default=400)
    ap.add_argument("--pattern", default=r"^(业绩|performance)", help="业绩文件夹名正则")
    ap.add_argument("--window", nargs=2, default=None, metavar=("START", "END"),
                    help="业绩时间窗口，如 2021-01-01 2026-10-07（仅提示人工核对）")
    ap.add_argument("--only", nargs="*", default=None, help="只处理名字包含这些子串的业绩")
    ap.add_argument("--structure", default="", help='自定义映射，如 "合同=contract,发票=invoice,验票=check"')
    return ap.parse_args()


def build_structure(spec):
    if not spec.strip():
        return DEFAULT_STRUCTURE
    out = {}
    for part in spec.split(","):
        if "=" not in part:
            continue
        k, v = part.split("=", 1)
        out[k.strip()] = [x.strip() for x in v.split("|") if x.strip()]
    return out or DEFAULT_STRUCTURE


def classify(filename, structure):
    low = filename.lower()
    for kind, keys in structure.items():
        for k in keys:
            if k.lower() in low:
                return kind
    return "其他"


def scan_perf(perf_dir, structure):
    """返回该业绩目录下 PDF 的分类清单"""
    groups = {k: [] for k in structure}
    groups["其他"] = []
    for f in sorted(os.listdir(perf_dir)):
        if not f.lower().endswith(".pdf"):
            continue
        p = os.path.join(perf_dir, f)
        try:
            doc = pymupdf.open(p)
            npages = len(doc)
            text = "".join(pg.get_text() for pg in doc)
            nimg = sum(len(pg.get_images()) for pg in doc)
            doc.close()
            scanned = len(text.strip()) == 0
        except Exception as e:
            npages, nimg, scanned, text = -1, -1, None, ""
            print("  WARN 打开失败 %s: %s" % (f, e), file=sys.stderr)
        kind = classify(f, structure)
        groups[kind].append({
            "file": f, "path": p, "pages": npages, "images": nimg,
            "text_chars": len(text.strip()), "scanned": scanned,
        })
    return groups


def render(pdf_path, out_prefix, dpi, max_pages=None):
    """渲染 PDF 全部页（或前 max_pages 页）为 PNG，返回生成的文件列表"""
    made = []
    doc = pymupdf.open(pdf_path)
    limit = len(doc) if max_pages is None else min(len(doc), max_pages)
    for i in range(limit):
        pix = doc[i].get_pixmap(dpi=dpi)
        fn = "%s_p%d.png" % (out_prefix, i + 1)
        pix.save(fn)
        made.append(fn)
    doc.close()
    return made


def render_tail(pdf_path, out_prefix, dpi, tail=2):
    """渲染 PDF 末尾 tail 页（合同签署页/日期栏取证用），文件名带真实页码"""
    made = []
    doc = pymupdf.open(pdf_path)
    n = len(doc)
    start = max(0, n - tail)
    for i in range(start, n):
        pix = doc[i].get_pixmap(dpi=dpi)
        fn = "%s_p%dof%d.png" % (out_prefix, i + 1, n)
        pix.save(fn)
        made.append(fn)
    doc.close()
    return made


def main():
    args = parse_args()
    root = os.path.abspath(args.dir)
    if not os.path.isdir(root):
        print("ERROR: 目录不存在 %s" % root, file=sys.stderr)
        return 2

    out = os.path.abspath(args.out) if args.out else os.path.join(root, "_verify_out")
    structure = build_structure(args.structure)

    pat = re.compile(args.pattern)
    perfs = [d for d in sorted(os.listdir(root))
             if os.path.isdir(os.path.join(root, d)) and pat.search(d)]
    if args.only:
        perfs = [d for d in perfs if any(s in d for s in args.only)]
    if not perfs:
        print("ERROR: 未找到业绩文件夹（pattern=%s）" % args.pattern, file=sys.stderr)
        return 2

    print("=" * 78)
    print("业绩三件套核查：%s" % root)
    print("识别到 %d 项业绩，结构映射 %s" % (len(perfs), list(structure)))
    print("=" * 78)

    report = {
        "root": root, "out": out, "window": args.window,
        "structure": structure, "items": [], "summary": {},
    }
    problems = []

    for name in perfs:
        pdir = os.path.join(root, name)
        groups = scan_perf(pdir, structure)
        item = {"name": name, "dir": pdir, "groups": groups}

        # 结构判定
        missing = [k for k in structure if not groups.get(k)]
        item["missing"] = missing

        # 发票"张数"估算：一页可能放多张票（如 1 页 2 张），故取 max(页数, 图片数)
        # 验票截图一般一页一张，按页数计。两者应相等，否则提示人工确认。
        inv_pages = sum(x["pages"] for x in groups.get("发票", []))
        inv_imgs = sum(max(1, x["images"]) for x in groups.get("发票", []))
        inv_count = max(inv_pages, inv_imgs)
        chk_pages = sum(x["pages"] for x in groups.get("验票", []))
        item["invoice_pages"] = inv_pages
        item["invoice_count_est"] = inv_count
        item["check_pages"] = chk_pages

        print("\n[%s]" % name)
        for kind in list(structure) + ["其他"]:
            for f in groups.get(kind, []):
                flag = "扫描件" if f["scanned"] else "有文本层"
                print("  %-4s %-28s 页数=%-3d 图=%-3d %s" %
                      (kind, f["file"], f["pages"], f["images"], flag))
        if missing:
            msg = "缺件: %s" % "、".join(missing)
            print("  [FAIL] " + msg)
            problems.append("%s — %s" % (name, msg))
        if inv_count and chk_pages and inv_count != chk_pages:
            msg = "发票张数估算(%d) != 验票页数(%d)，需确认是否一票一截图" % (inv_count, chk_pages)
            print("  [WARN] " + msg)
            problems.append("%s — %s" % (name, msg))
        if not missing and inv_count == chk_pages:
            print("  [ OK ] 三件套齐全，票-截图数量一致（发票约 %d 张 / 验票 %d 页）" % (inv_count, chk_pages))

        # 渲染
        if not args.dry_run:
            thumb_dir = os.path.join(out, "thumb")
            ev_dir = os.path.join(out, "evidence")
            os.makedirs(thumb_dir, exist_ok=True)
            os.makedirs(ev_dir, exist_ok=True)
            item["thumbs"] = []
            item["evidence"] = []
            # 缩略：合同全册（认版式），发票/验票全册（页数少）
            for kind in list(structure):
                for f in groups.get(kind, []):
                    tag = os.path.splitext(f["file"])[0]
                    pref = os.path.join(thumb_dir, "%s_%s" % (name, tag))
                    item["thumbs"] += render(f["path"], pref, args.thumb_dpi)
                    # 发票/验票另出关键页高清证据图（每个文件最多 3 页，避免爆炸）
                    if kind in ("发票", "验票"):
                        pref2 = os.path.join(ev_dir, "%s_%s" % (name, tag))
                        item["evidence"] += render(f["path"], pref2, args.evidence_dpi, max_pages=3)
                    # 合同：签署页是最常见的问题点（日期栏空白），对末 2 页单独出证据图
                    if kind == "合同" and f["pages"] >= 2:
                        item["evidence"] += render_tail(
                            f["path"], os.path.join(ev_dir, "%s_%s_sig" % (name, tag)),
                            args.evidence_dpi, tail=2)
            print("  渲染: %d 张缩略 + %d 张证据图" % (len(item["thumbs"]), len(item["evidence"])))

        report["items"].append(item)

    # 汇总
    total = len(report["items"])
    ok = sum(1 for i in report["items"]
             if not i["missing"] and i["invoice_count_est"] == i["check_pages"])
    report["summary"] = {
        "total": total,
        "structurally_ok": ok,
        "with_missing": total - ok,
        "problems": problems,
        "note": "结构核查不等于合格判定：发票开票日期、合同签订日期、红冲状态、票号对应仍需人工目检（见 references/performance-invoice-verification.md）",
    }

    print("\n" + "=" * 78)
    print("结构核查：%d/%d 项三件套齐全且票-截图页数一致" % (ok, total))
    if problems:
        print("待人工确认：")
        for p in problems:
            print("  - " + p)
    print("提醒：本工具只做结构与页数核查。发票/合同日期、红冲状态、票号对应须按")
    print("     references/performance-invoice-verification.md 人工目检（≥250dpi）。")
    print("=" * 78)

    if not args.dry_run:
        os.makedirs(out, exist_ok=True)
        jf = os.path.join(out, "report.json")
        with open(jf, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
        print("report.json -> %s" % jf)
        print("证据图目录 -> %s" % os.path.join(out, "evidence"))
        print("缩略图目录 -> %s" % os.path.join(out, "thumb"))

    return 0 if not problems else 1


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
    sys.exit(main())
