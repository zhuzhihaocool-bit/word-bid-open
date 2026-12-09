#!/usr/bin/env python3
"""扫描件PDF定位合同页：pypdf无文本层时，pymupdf渲染+RapidOCR逐页识别，
按合同标题关键词与签字页特征输出命中页码。
用法：python3 ocr_locate.py <文件.pdf> [--tail 70]（只扫最后N页，合同通常在附件区尾部）
"""
import sys, os, argparse
import pymupdf
from rapidocr_onnxruntime import RapidOCR

TITLE_KEYS = ['委托合同', '评估服务合同', '业务约定书', '委托估价函']
SIGN_KEYS = ['签订日期', '签章', '甲方', '乙方', '签字', '公章']

def ocr_page(page, zoom=1.6):
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
    res, _ = RapidOCR()(pix.tobytes('png'))
    return ''.join(r[1] for r in res) if res else ''

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('pdf'); ap.add_argument('--tail', type=int, default=70)
    a = ap.parse_args()
    doc = pymupdf.open(a.pdf)
    n = len(doc)
    start = max(0, n - a.tail)
    ocr = RapidOCR()
    hits = []
    for i in range(n - 1, start - 1, -1):
        t = ocr_page(doc[i])
        if not t:
            continue
        title = any(k in t[:500] for k in TITLE_KEYS)
        sign = any(k in t for k in SIGN_KEYS)
        if title or sign:
            snip = ''
            for k in TITLE_KEYS:
                p = t.find(k)
                if p >= 0:
                    snip = t[max(0, p-15):p+45]; break
            hits.append((i+1, ('T' if title else '')+('S' if sign else ''), snip))
            print(f'p{i+1} [{"T" if title else ""}{"S" if sign else ""}] {snip}')
        sys.stdout.write(f'\r{i+1}/{n}'); sys.stdout.flush()
    print()
    # 合同页范围 = 标题命中页 → 之后第一个非合同特征页前
    pages = sorted(h[0] for h in hits if 'T' in h[1])
    if pages:
        print(f'建议合同起始页: {pages[0]}（以连续命中段为准，人工确认签字页后截止）')

if __name__ == '__main__':
    main()
