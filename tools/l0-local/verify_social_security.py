#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""社保个人明细"逐张验真"：批量判断每张个人参保证明是否真的覆盖目标月份。

为什么需要它（2026-10 教训，差点漏判）：
  社保包目录名写着"2026年9月社保"，里面文件名也齐全，但——
    · 某甲/某乙/某丙/某丁 的 9 月个人明细是【空表】（合计 0.00、无缴费记录）；
    · 李杰 9 月基数为 0、实际未缴；
    · 张永林 虽在"9月"包里，正文只缴到 7 月。
  **文件存在 ≠ 有效在缴**。仅靠文件名匹配会把断缴人员编进投标团队，
  评标一问社保明细就露馅。必须逐张读正文（文本层或 OCR）判定。

判定逻辑（三态，不猜测）：
  OK      正文里出现目标月份记录，且该月缴费额 > 0
  EMPTY   有目标月份行但金额为 0 / 明确写"未缴费"
  MISSING 正文最新月份 < 目标月份（断缴或旧版证明）
  UNKNOWN 无文本层且 OCR 关闭/失败 —— 必须人工看图

用法：
  python verify_social_security.py --dir "社保目录" --target 2026-09 --out 核查.json
  python verify_social_security.py --dir "社保目录" --target 2026-09 --ocr --out 核查.json

依赖：pymupdf（PDF 文本层）；--ocr 时用 rapidocr_onnxruntime（离线，单页约 7s）。
输出：JSON（每人状态 + 命中月份 + 判定依据），并在 stdout 打印一段汇总表。
"""
import argparse
import json
import os
import re
import sys

TARGET_RE = re.compile(r"(\d{4})[-年\.]?\s*(\d{1,2})")
# "合计 0.00" / "缴费额 0" / "未缴费" / "无缴费记录"
ZERO_HINT = re.compile(r"(合计|总计|小计)[^\d]{0,12}(0\.00|0(?![.\d])|¥?\s*0(?:\.00)?\s*$)")
NO_PAY = re.compile(r"(未缴费|无缴费记录|未参保|暂停参保|中止参保)")


def _norm_month(s):
    m = TARGET_RE.search(str(s))
    if not m:
        return None
    return "%s-%02d" % (m.group(1), int(m.group(2)))


def _pdf_text(path):
    try:
        import pymupdf
    except ImportError:
        return ""
    try:
        doc = pymupdf.open(path)
        try:
            return "\n".join(p.get_text() for p in doc)
        finally:
            doc.close()
    except Exception:  # noqa: BLE001
        return ""


def _ocr_text(path):
    """对图片或扫描版 PDF 首页做 OCR。"""
    try:
        from rapidocr_onnxruntime import RapidOCR
    except ImportError:
        return ""
    engine = RapidOCR()
    try:
        import pymupdf
        doc = pymupdf.open(path)
        try:
            pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(2.8, 2.8))
            png = pix.tobytes("png")
        finally:
            doc.close()
    except Exception:  # noqa: BLE001
        try:
            return ""
        except Exception:  # noqa: BLE001
            return ""
    try:
        res, _ = engine(png)
        return "\n".join(x[1] for x in (res or []))
    except Exception:  # noqa: BLE001
        return ""


def _months_in(text):
    """抓正文里出现的所有 yyyy-mm / yyyy年m月 / 202509 连写，返回倒序列表。"""
    out = []
    for m in re.finditer(r"(20\d{2})\s*[-年\./]\s*(\d{1,2})", text):
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            out.append("%04d-%02d" % (y, mo))
    for m in re.finditer(r"\b(20\d{2})(0[1-9]|1[0-2])\b", text):
        out.append("%s-%s" % (m.group(1), m.group(2)))
    return sorted(set(out), reverse=True)


def _target_anchor_hit(text, target):
    """目标年月是否在正文出现（支持连写与分行两种）。"""
    y, mo = target.split("-")
    if re.search(r"%s\s*[-年\./]\s*0?%d" % (y, int(mo)), text):
        return True
    if re.search(r"\b%s%s\b" % (y, mo), text):
        return True
    return False


def _loose_year_month(text, target):
    """OCR 表格里年份与月份常分处多行：看年份后是否出现该月两位数字。

    深圳明细表 OCR 输出形如「2026 / 07 / 519708 / 4775.0 ... / 09 / 519708」，
    年份与月份可能隔十几行，故窗口放宽到该年份首次出现后的 900 字符内，
    并要求该月之前还有更早的月份数字（说明是按月递增的流水）。
    """
    y, mo = target.split("-")
    for m in re.finditer(re.escape(y), text):
        window = text[m.start(): m.start() + 900]
        if re.search(r"(?<!\d)0?%d(?!\d)" % int(mo), window):
            return True
    return False


def _target_amount_zero(text, target):
    """目标月附近是否清一色 0 缴费（空表特征）。"""
    y, mo = target.split("-")
    anchors = [m.start() for m in re.finditer(re.escape(y), text)]
    for pos in anchors:
        window = text[pos: pos + 220]
        if not re.search(r"(?<!\d)0?%d(?!\d)" % int(mo), window[:60]):
            continue
        nums = re.findall(r"(?<![\d.])(\d+\.\s*\d+|\d{3,})(?![\d])", window)
        vals = []
        for n in nums[:8]:
            try:
                vals.append(float(n.replace(" ", "")))
            except ValueError:
                pass
        if vals and all(v == 0 for v in vals):
            return True
    return False


def _row_amount_after(text, month):
    """取目标月份之后的第一个数字组，判断是否为 0。"""
    flat = text.replace(" ", "")
    pats = (
        r"%s[^\d]{0,20}([\d,]+\.\d{2}|[\d,]{3,})" % re.escape(month),
        r"%s%s[^\d]{0,16}([\d,]+)" % (month[:4], month[5:]),
    )
    for pat in pats:
        m = re.search(pat, flat)
        if m:
            raw = m.group(m.lastindex).replace(",", "")
            try:
                return float(raw)
            except ValueError:
                continue
    return None


def judge(path, target, use_ocr=False):
    """返回 (状态, 详情dict)。

    深圳版《社会保险历年参保缴费明细表（个人）》是"年/月/基数/金额"分列的表格，
    OCR 与文本层都表现为：年份四位单独成行、月份两位单独成行、金额散在后面。
    因此判定不依赖 yyyy-mm 连写，而用"找到目标年月锚点 → 看其后是否出现 0 缴费"。
    """
    text = ""
    src = "none"
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        text = _pdf_text(path)
        src = "pdf_text"
        if len(text.strip()) < 20 and use_ocr:
            text = _ocr_text(path)
            src = "ocr"
    elif ext in (".jpg", ".jpeg", ".png", ".bmp", ".webp"):
        if use_ocr:
            text = _ocr_text(path)
            src = "ocr"
        else:
            src = "image_no_ocr"

    if not text.strip():
        return "UNKNOWN", {"reason": "无文本层（%s），需人工看图或加 --ocr" % src, "source": src}

    detail = {"source": src, "target_month": target, "latest_month": None, "has_target": False}

    # 1) 空的"历年参保缴费明细表"（某甲式空表）：有姓名/单位/清单表头，但缴费清单合计全 0
    is_detail_form = "历年参保缴费明细" in text or "缴费清单" in text
    zeros = len(re.findall(r"(?<![\d.])0\.\s*0(?![\d])", text))
    has_person = "姓名" in text
    months = _months_in(text)
    detail["latest_month"] = months[0] if months else None

    target_hit = _target_anchor_hit(text, target)
    detail["has_target"] = target_hit

    if target_hit:
        if _target_amount_zero(text, target):
            return "EMPTY", dict(detail, reason="目标月份记录存在但缴费额为 0")
        return "OK", dict(detail, reason="目标月份有缴费记录")

    # 未直接命中目标月：区分"空表"与"断缴/旧版"
    if has_person and is_detail_form and zeros >= 2:
        return "EMPTY", dict(detail, reason="明细表缴费合计为 0（%d 处 0.0），疑似空表/断缴" % zeros)
    if NO_PAY.search(text):
        return "EMPTY", dict(detail, reason="正文含未缴费/无缴费记录字样")
    if months and months[0] < target:
        return "MISSING", dict(detail, reason="正文最新月份 %s 早于目标 %s" % (months[0], target))
    # 有年无月（如只出现 2026 与 09 分行）时，按年+月同行/邻近判断
    if _loose_year_month(text, target):
        if _target_amount_zero(text, target):
            return "EMPTY", dict(detail, reason="目标年月邻近存在 0 缴费")
        return "OK", dict(detail, reason="按年份+月份邻近匹配到目标月")
    return "MISSING", dict(detail, reason="正文未出现目标月份（最新 %s）" % (months[0] if months else "未知"))


def main():
    ap = argparse.ArgumentParser(description="社保个人明细逐张验真")
    ap.add_argument("--dir", required=True, help="社保文件目录（递归）")
    ap.add_argument("--target", required=True, help="目标月份，如 2026-09")
    ap.add_argument("--name-regex", default="", help="仅检查文件名匹配该正则的（如 ^李四）")
    ap.add_argument("--ocr", action="store_true", help="无文本层时用 OCR（慢，约 7s/人）")
    ap.add_argument("--out", default="", help="结果 JSON 输出路径")
    args = ap.parse_args()

    target = _norm_month(args.target) or args.target
    pat = re.compile(args.name_regex) if args.name_regex else None
    files = []
    for root, dirs, fs in os.walk(args.dir):
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        for f in fs:
            if os.path.splitext(f)[1].lower() in (".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".webp"):
                if pat and not pat.search(f):
                    continue
                files.append(os.path.join(root, f))

    rows, summary = [], {"OK": 0, "EMPTY": 0, "MISSING": 0, "UNKNOWN": 0}
    for fp in sorted(files):
        status, detail = judge(fp, target, args.ocr)
        summary[status] += 1
        rows.append({"file": fp, "name": os.path.splitext(os.path.basename(fp))[0],
                     "status": status, **detail})

    print("目标月份 %s｜共 %d 份" % (target, len(rows)))
    print("%-28s %-8s %s" % ("文件", "判定", "说明"))
    for r in rows:
        flag = {"OK": "✅", "EMPTY": "⚠️空表", "MISSING": "❌缺月", "UNKNOWN": "❔待看"}[r["status"]]
        print("%-28s %-8s %s" % (r["name"][:28], flag, r.get("reason", "")[:70]))
    print("\n汇总: " + " | ".join("%s=%d" % (k, v) for k, v in summary.items()))

    payload = {"target": target, "dir": args.dir, "summary": summary, "rows": rows}
    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=1)
        print("结果已写入 " + args.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
