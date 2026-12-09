# -*- coding: utf-8 -*-
"""
pdf_attachments.py — 投标附件 PDF 三件套工具：按页提取 / 叠加文字清洗 / 顺序合并

背景（03266D 国网项目沉淀，2026-10-16）：
  投标工具要求业绩附件"合同/发票/验票"分件上传。素材往往来自成品投标文件 PDF
  （Word 导出的扫描图+叠加文字），需要：从 Word 源重转 PDF → 按页切出附件 →
  清除叠加文字（序号标题/分区标签/页码）→ 合成上传件。

子命令:
  extract  按页范围从源 PDF 提取子文件（配置 JSON）
  clean    清洗叠加文字层（redaction），日期类填空默认白名单保留（关键！）
  merge    多个 PDF 顺序合并为一个（合同→发票→验票）

用法:
  python pdf_attachments.py extract --src <pdf> --config cfg.json [--dry-run]
  python pdf_attachments.py clean  --pdf <pdf> [--keep-pattern <regex>]... [--dry-run] [--audit-only]
  python pdf_attachments.py merge  --parts a.pdf,b.pdf,c.pdf --out merged.pdf [--dry-run]

cfg.json (extract):
  [
    {"out": "业绩01_江苏自动化所/1_合同.pdf", "pages": "13-20"},
    {"out": "业绩01_江苏自动化所/2_发票.pdf", "pages": "21"},
    {"out": "业绩01_江苏自动化所/3_验票.pdf", "pages": "22"}
  ]
  pages 支持 "13-20" / "13" / "13,15,17"（混合逗号分隔）

铁律（血泪教训）:
  1. clean 前必须先 --dry-run 审计！输出"将删除的块"+"将保留的块"两份清单，
     人工确认无日期/金额/编号等关键信息将被误删。合同签署日期=关键信息，
     采购文件明文规定"合同无法辨认签订日期的，不予认可"。
  2. clean 默认白名单保留日期格式块（2025年3月10日 / 2024  1  30 / 8  13）；
     另有自定义保留需求用 --keep-pattern 追加正则（按行匹配）。
  3. 所有操作后自动回读验证（页数/图片数/残留文字），FAIL 退出码 2。
  4. 输出 PDF 覆盖写前自动生成 .bak 备份（同目录 .bak 后缀，可选 --no-backup）。

退出码: 0=全部 PASS / 2=有 FAIL
"""
import argparse
import json
import os
import re
import shutil
import sys

import pymupdf

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")

# 默认白名单：日期类填空（合同签署日期等关键信息，绝不删除）
DATE_KEEP_PATTERNS = [
    re.compile(r"^\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日$"),  # 2025 年3 月10 日
    re.compile(r"^\d{4}\s*年\s*\d{1,2}\s*月$"),                  # 2025 年5 月
    re.compile(r"^\d{4}\s+\d{1,2}\s+\d{1,2}$"),                  # 2024   1   30
    re.compile(r"^\d{1,2}\s+\d{1,2}$"),                          # 8  13（月日填空）
]


def _parse_pages(spec: str, total: int):
    """'13-20' / '13' / '13,15,17' → 0-based 页索引列表（升序去重）"""
    idx = set()
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            a, b = int(a), int(b)
            for p in range(a, b + 1):
                idx.add(p - 1)
        else:
            idx.add(int(part) - 1)
    out = sorted(i for i in idx if 0 <= i < total)
    if not out:
        raise ValueError(f"页范围 '{spec}' 在 1-{total} 内无有效页")
    return out


def _page_stats(doc):
    return [len(pg.get_images()) for pg in doc]


def cmd_extract(args):
    src = pymupdf.open(args.src)
    cfg = json.load(open(args.config, encoding="utf-8"))
    base = args.out_dir or os.path.dirname(os.path.abspath(args.config))
    fails = []
    rows = []
    for item in cfg:
        out = item["out"]
        if not os.path.isabs(out):
            out = os.path.join(base, out)
        pages = _parse_pages(item["pages"], len(src))
        exp_pages = len(pages)
        if args.dry_run:
            rows.append({"out": out, "pages": item["pages"], "n": exp_pages})
            print(f"[DRY] {out}  <- p{item['pages']} ({exp_pages}p)")
            continue
        new = pymupdf.open()
        new.insert_pdf(src, from_page=pages[0], to_page=pages[-1])
        # 非连续页：用 select 过滤
        if pages != list(range(pages[0], pages[-1] + 1)):
            new.select(pages)
        os.makedirs(os.path.dirname(out), exist_ok=True)
        new.save(out, garbage=3, deflate=True)
        new.close()
        # 回读验证
        chk = pymupdf.open(out)
        n = len(chk)
        chk.close()
        ok = (n == exp_pages)
        if not ok:
            fails.append(f"{out}: pages {n} != {exp_pages}")
        rows.append({"out": out, "pages": item["pages"], "n": n, "ok": ok})
        print(f"{'PASS' if ok else 'FAIL'} {out}  ({n}p)")
    src.close()
    print(json.dumps({"cmd": "extract", "count": len(rows), "fails": fails}, ensure_ascii=False))
    return 2 if fails else 0


def cmd_clean(args):
    patterns = list(DATE_KEEP_PATTERNS)
    for p in (args.keep_pattern or []):
        patterns.append(re.compile(p))

    def is_keep(text):
        for line in text.split("\n"):
            line = line.strip()
            if line and any(pat.match(line) for pat in patterns):
                return True
        return False

    pdf = args.pdf
    doc = pymupdf.open(pdf)
    n_pages = len(doc)
    before_imgs = _page_stats(doc)

    will_delete, will_keep = [], []
    for i, pg in enumerate(doc):
        for b in pg.get_text("blocks"):
            t = (b[4] or "").strip()
            if not t:
                continue
            rec = {"page": i + 1, "text": t.replace("\n", " / ")[:80]}
            if is_keep(t):
                will_keep.append(rec)
            else:
                will_delete.append(rec)

    print(f"=== 审计 {os.path.basename(pdf)}: {n_pages}p, "
          f"块 {len(will_delete) + len(will_keep)}（删 {len(will_delete)} / 留 {len(will_keep)}）===")
    print("--- 将删除的块 ---")
    for r in will_delete:
        print(f"  p{r['page']}: {r['text']!r}")
    print("--- 将保留的块（白名单）---")
    for r in will_keep:
        print(f"  p{r['page']}: {r['text']!r}")

    if args.audit_only or args.dry_run:
        print(json.dumps({"cmd": "clean", "mode": "dry-run",
                          "delete": len(will_delete), "keep": len(will_keep)}, ensure_ascii=False))
        return 0

    # 执行清洗
    added = 0
    for pg in doc:
        cnt = 0
        for b in pg.get_text("blocks"):
            t = (b[4] or "").strip()
            if not t:
                continue
            if is_keep(t):
                continue
            r = pymupdf.Rect(b[0] - 1, b[1] - 1, b[2] + 1, b[3] + 1)
            pg.add_redact_annot(r, fill=None)
            cnt += 1
        if cnt:
            pg.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                                graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
        added += cnt

    if not args.no_backup:
        bak = pdf + ".bak"
        if not os.path.exists(bak):
            shutil.copy2(pdf, bak)
            print(f"backup -> {bak}")
    tmp = pdf + ".tmp~"
    doc.save(tmp, garbage=3, deflate=True)
    doc.close()

    # 回读验证：页数/图片数不变；残留文字全部在白名单
    chk = pymupdf.open(tmp)
    after_imgs = _page_stats(chk)
    remains = []
    for i, pg in enumerate(chk):
        t = pg.get_text().strip()
        if t:
            remains.append({"page": i + 1, "text": t.replace("\n", " / ")[:80]})
    chk.close()
    ok = (len(after_imgs) == n_pages and after_imgs == before_imgs)
    bad = [r for r in remains if not any(
        pat.match(seg.strip()) for seg in r["text"].split(" / ") for pat in patterns)]
    if not ok or bad:
        os.remove(tmp)
        print(f"FAIL: pages/imgs mismatch or unexpected remains: {bad}")
        print(json.dumps({"cmd": "clean", "fails": bad if bad else "img-mismatch"}, ensure_ascii=False))
        return 2
    os.replace(tmp, pdf)
    print(f"PASS cleaned {pdf}: redacts={added}, kept={len(will_keep)}")
    for r in remains:
        print(f"  remain p{r['page']}: {r['text']!r}")
    print(json.dumps({"cmd": "clean", "redacts": added, "kept": len(will_keep),
                      "remains": remains}, ensure_ascii=False))
    return 0


def cmd_merge(args):
    parts = [p.strip() for p in args.parts.split(",") if p.strip()]
    exp_pages, exp_imgs = [], []
    for p in parts:
        d = pymupdf.open(p)
        exp_pages.append(len(d))
        exp_imgs.append(sum(len(pg.get_images()) for pg in d))
        d.close()
    if args.dry_run:
        print(f"[DRY] merge {parts} -> {args.out} ({sum(exp_pages)}p)")
        return 0
    m = pymupdf.open()
    for p in parts:
        d = pymupdf.open(p)
        m.insert_pdf(d)
        d.close()
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    m.save(args.out, garbage=3, deflate=True)
    m.close()
    chk = pymupdf.open(args.out)
    n = len(chk)
    ni = sum(len(pg.get_images()) for pg in chk)
    chk.close()
    ok = (n == sum(exp_pages) and ni == sum(exp_imgs))
    print(f"{'PASS' if ok else 'FAIL'} merge -> {args.out}: {exp_pages} -> {n}p, imgs {ni}")
    print(json.dumps({"cmd": "merge", "out": args.out, "pages": n, "imgs": ni, "ok": ok},
                     ensure_ascii=False))
    return 0 if ok else 2


def main():
    ap = argparse.ArgumentParser(description="投标附件PDF三件套：提取/清洗/合并")
    sub = ap.add_subparsers(dest="cmd", required=True)

    a = sub.add_parser("extract", help="按页范围从源 PDF 提取子文件")
    a.add_argument("--src", required=True)
    a.add_argument("--config", required=True, help="JSON: [{out, pages}]")
    a.add_argument("--out-dir", default=None, help="输出基准目录（默认=config 同目录）")
    a.add_argument("--dry-run", action="store_true")
    a.set_defaults(fn=cmd_extract)

    c = sub.add_parser("clean", help="清洗叠加文字层（redaction，日期白名单保留）")
    c.add_argument("--pdf", required=True)
    c.add_argument("--keep-pattern", action="append", help="追加保留正则（可多次）")
    c.add_argument("--dry-run", action="store_true")
    c.add_argument("--audit-only", action="store_true", help="只审计，不修改")
    c.add_argument("--no-backup", action="store_true")
    c.set_defaults(fn=cmd_clean)

    m = sub.add_parser("merge", help="多个 PDF 顺序合并")
    m.add_argument("--parts", required=True, help="逗号分隔路径，按顺序合并")
    m.add_argument("--out", required=True)
    m.add_argument("--dry-run", action="store_true")
    m.set_defaults(fn=cmd_merge)

    args = ap.parse_args()
    sys.exit(args.fn(args))


if __name__ == "__main__":
    main()
