# -*- coding: utf-8 -*-
"""check_tax_amount.py — 从完税证明 PDF 逐项求和，并与「金额合计（大写）」互校。

为什么需要：换期重打完税证明时最容易错的是金额而不是图片。实测踩坑——
把税种行与社保行一起正则求和得 778,035.14，而 PDF 大写合计是
「叁拾捌万玖仟零壹拾柒元伍角柒分」= 389,017.57。**只加税种行、撇开社保行**
才对（社保另有参保证明，不可混算）。

识别逻辑（按 PDF 文字层行扫描）：
  1. 命中「合计/小计/共计/总额」→ 进入合计块，其后的大写金额行与 ¥数字行
     分别记为「大写合计」「数字合计」，不再当税种项（合计在 PDF 里占多行）。
  2. 命中「YYYY-MM-DD 至 YYYY-MM-DD」→ 记为当前税款所属期。
  3. 命中 ¥金额 → 记为一个税种项（当前税种含社保关键词且 --exclude-social
     时跳过）。
  4. 不含数字且 ≤12 字的短行 → 视为税种名（排除表头固定行）。

用法：
    python check_tax_amount.py 完税证明.pdf
    python check_tax_amount.py 完税证明.pdf --month-only      # 只统计单月口径
    python check_tax_amount.py 完税证明.pdf --include-social  # 不排除社保行

输出 JSON（stdout）：{ok, pdf, items[], count, total, declared_total,
chinese_amount, match, status}

输出后务必人工再渲一页 PDF 目视核对数字（OCR/文字层都可能漏行）。
依赖：pymupdf。
"""
import argparse
import json
import os
import re
import sys


def check_tax_amount(pdf, month_only=False, exclude_social=True):
    if not os.path.exists(pdf):
        return {"ok": False, "error": "文件不存在: %s" % pdf}

    try:
        import pymupdf
    except ImportError:
        return {"ok": False, "error": "需要 pymupdf：pip install pymupdf"}

    doc = pymupdf.open(pdf)
    text = doc[0].get_text()
    doc.close()

    SOCIAL_KW = ('社会保险', '社保', '养老', '医疗', '失业', '工伤', '生育')
    # 合计行必须排除，否则重复计数：PDF 里合计占两行
    #   [n]   金额合计（大写）
    #   [n+1] 叁拾捌万玖仟零壹拾柒元伍角柒分
    #   [n+2] ¥389017.57          ← 这行才是数字合计，不能当项目
    TOTAL_KW = ('合计', '小计', '共计', '总额')
    NUM = re.compile(r'¥\s*([\d,]+\.\d{2})')
    CN_NUM = re.compile(r'[零壹贰叁肆伍陆柒捌玖拾佰仟万亿]+元')
    PERIOD = re.compile(r'\d{4}-\d{2}-\d{2}\s*至\s*\d{4}-\d{2}-\d{2}')

    lines = [l.strip() for l in text.split('\n') if l.strip()]
    items = []
    declared = None
    cn_amount = None
    cur_tax, cur_period = None, None
    in_total_block = False

    for ln in lines:
        # 进入合计块：其后的大写/¥数字都是合计，不是税种项
        if any(k in ln for k in TOTAL_KW):
            in_total_block = True
            cur_tax, cur_period = None, None
            continue
        if in_total_block:
            if CN_NUM.search(ln) and cn_amount is None:
                cn_amount = ln.strip()
                continue
            m2 = NUM.search(ln)
            if m2 and declared is None:
                declared = float(m2.group(1).replace(',', ''))
                continue
            # 合计块里其他行（备注/盖章等）忽略
            if '备' in ln or '注' in ln or '税务机关' in ln or '盖章' in ln:
                in_total_block = False
            continue

        if PERIOD.search(ln):
            cur_period = re.sub(r'\s+', '', ln)
            continue
        m = NUM.search(ln)
        if m:
            amt = float(m.group(1).replace(',', ''))
            if exclude_social and cur_tax and any(k in cur_tax for k in SOCIAL_KW):
                cur_tax, cur_period = None, None
                continue
            items.append({"tax": cur_tax or '?', "period": cur_period or '?', "amount": amt})
            cur_tax, cur_period = None, None
            continue
        # 税种名行：不含数字、不是表头
        if not re.search(r'\d', ln) and len(ln) <= 12 and ln not in (
                '税种', '税务机关', '纳税人名称', '纳税人识别号',
                '税款所属时期', '入（退）库日期', '实缴（退）金额', '填发日期'):
            cur_tax = ln

    total = round(sum(i['amount'] for i in items), 2)
    match = (declared is not None and abs(total - declared) < 0.01)

    return {
        "ok": True,
        "pdf": os.path.basename(pdf),
        "items": items,
        "count": len(items),
        "total": total,
        "declared_total": declared,
        "chinese_amount": cn_amount,
        "month_only": month_only,
        "match": match,
        "status": ("✓ 逐项和与PDF合计一致" if match else
                   ("⚠ 不一致：逐项和 %.2f vs PDF合计 %s" % (total, declared)
                    if declared is not None else
                    "⚠ 未识别到PDF合计行，请目视核对")),
    }


def main():
    ap = argparse.ArgumentParser(description="完税证明 PDF 逐项求和并与合计互校")
    ap.add_argument("pdf", help="完税证明 PDF 路径")
    ap.add_argument("--month-only", action="store_true",
                    help="只统计单月口径（用于「其中 N 月单月缴纳税款 X 元」）")
    ap.add_argument("--include-social", action="store_true",
                    help="不排除社保类行（默认排除）")
    args = ap.parse_args()

    result = check_tax_amount(args.pdf, month_only=args.month_only,
                              exclude_social=not args.include_social)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get("ok") else 2


if __name__ == "__main__":
    sys.exit(main())
