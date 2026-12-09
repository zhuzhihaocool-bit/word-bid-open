# -*- coding: utf-8 -*-
"""
letter_table_swap.py — 表格式往来函换内容（退保证金/退款申请/费用请款一类）

为什么单独做：这类函正文只有一个表格（项目/业务员/金额/时间/单位），
套用历史同型函时看似"只改几个字"，实则必踩两个坑（2026-11-25 甲项目→乙单位实测）：

  ① **改字后表格开始莫名断行**。模板表格是 `tblW=auto` + `tblLayout` 缺省(自动)
     + 每格 `tcW=auto`，Word 会按新文字重新分配列宽。"2026-11-4" 变成
     "2026-11-23 17:04" 后，日期列被压窄，Word 在连字符处断成
     "2026-11-" / "23 17:04"——只改 gridCol 无效，因为自动布局根本不看 gridCol。
     **必须同时置 `tblLayout=fixed` + 逐格写 `tcW(dxa)`**，否则改了等于没改
     （实测连续改三次 gridCol，导出 PDF 哈希一模一样）。
  ② **红章浮动图极易被顺手改坏**。只允许动文字，章图 `wp:extent`、
     锚点 `positionH/V` 一律零改动，脚本做字节级比对。

用法（venv python）:
  python letter_table_swap.py --spec s.json --dry-run     # 先看替换点是否唯一
  python letter_table_swap.py --spec s.json               # 落盘 + 全项校验
  python letter_table_swap.py --spec s.json --no-pdf      # 不导 PDF 校验

s.json（最小可用）:
{
  "template": "D:/…/往来函（某土地发展中心 退保证金 退款申请）.docx",
  "out":      "D:/…/往来函（某中标单位 … 退保证金 退款申请）.docx",
  "repl": [
    {"old": "打款时间",         "new": "退款时间",       "count": 1},
    {"old": "招标代理机构",     "new": "退款单位",       "count": 1},
    {"old": "5000.00",          "new": "200.00",         "count": 2},   # 明细+合计
    {"old": "2026-11-4",        "new": "2026-11-23",     "count": 1},
    {"old": "天津市振坤管理咨询有限公司", "new": "某中标单位环保技术有限公司", "count": 1}
  ],
  "table": {"font_pt": 10.5, "min_pad_twips": 240, "total_twips": 8296},
  "checks": {"must": ["某中标单位"], "forbid": ["某项目", "某项目编号", "5000"]}
}

设计要点:
  - `repl` 命中数必须 == count，不等直接中止（防止"以为改了一处其实有两处/一处没中"）。
    old **不必是整句**：先在 <w:t> 里找整节点相等，再退化为节点内子串唯一替换；
    仍 0 命中说明该文本跨 run，报错时会列出候选整段原文供直接抄进 spec。
    （2026-11-25 某化工集团：正文一句里既有单位名又有"17:04"，只传片段而工具只认整节点时
      命中 0，误判成"模板没这句"，白跑一轮。）
  - `table` 缺省即自动，三层定宽：hard = 最长不可断原子串（`2026-11-23`、`200.00`
    这类 `[\\w.\\-/]+` 串）+ pad，铁律不让；soft = 中文列每行至少 `min_cn_per_line`
    个字（默认 6；表头按 3 字算，因为"是否退回总部"这种表头本来就是折着排）；
    want = 整段单行。空间不足时以 hard 为底、按 (soft-hard) 比例分配。
    只按原子串算会出现"天津乙客户化工/进出口有限责/任公司"还行、但被压到每行 4 字的竖条。
  - `table.widths` 给了就照抄，不再自动算（人工微调时用）。注意：**widths 现在真的生效**，
    因为 tcW 匹配的是任意 dxa 值，不再只认 `w:w="0" w:type="auto"`（旧版静默失效）。
  - 校验项：替换计数 / 表格总宽 == 版心宽 / 红章锚点字节一致 / PDF 页数 /
    **PDF 里日期或金额被换行切断**（正则自动识别，这是坑①的唯一硬证据）/
    must 缺词与 forbid 残留（在去空白归一化文本上比对，中文长词被换行切开不误报）/
    每列 cn_per_line（< 5 字/行 告警：被压成竖条）。
退出码: 0 全过；2 有 FAIL
"""
import argparse
import json
import os
import re
import shutil
import sys
import zipfile

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

# 版心宽（twips）：A4 11906 - 左右页边距 1800*2；模板实测 8296
DEFAULT_TOTAL = 8296
DATE_BREAK = re.compile(r"\d{4}[-－–]\d{1,2}[-－–]?\s*\n")      # 2026-11- 断了
AMOUNT_BREAK = re.compile(r"\d+\.\s*\n\s*\d{2}")                # 5000. 断成 .00
ATOMIC = re.compile(r"[0-9A-Za-z][0-9A-Za-z.\-/]*")              # 不可拆的原子串


# ------------------------------------------------------------------ 工具
def read_doc_xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8")


def write_doc_xml(src, dst, new_xml):
    tmp = dst + ".tmp"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data = new_xml.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, dst)


def seal_anchor(xml):
    m = re.search(r"<wp:anchor.*?</wp:anchor>", xml, re.S)
    return m.group(0) if m else None


WT = re.compile(r"(<w:t(?:\s[^>]*)?>)(.*?)(</w:t>)", re.S)


def replace_wt(xml, old, new):
    """在 <w:t> 里替换文字；返回 (新xml, 命中数)。

    三级策略（2026-11-25 某化工集团实测：只认"整节点"会让同一句话里
    "某中标单位环保技术有限公司"命中 0，因为它在长 run 的中间）：

      ① 整节点相等 —— 最常见，一个 run 正好一句/一格；
      ② 节点内子串  —— 长 run 中间的一段（如正文句里的单位名、日期时点）；
      ③ 全 0 命中时抛明细，提示该文本**跨 run**，需传整段 <w:t> 原文。
    """
    # ① 整节点
    pat = re.compile(r"(<w:t(?:\s[^>]*)?>)" + re.escape(old) + r"(</w:t>)")
    xml2, n = pat.subn(lambda m: m.group(1) + new + m.group(2), xml)
    if n:
        return xml2, n

    # ② 节点内子串（保留该 run 的其余文字与格式）
    total = sum(len(re.findall(re.escape(old), m[1])) for m in WT.findall(xml))
    if total:
        def sub(m):
            return m.group(1) + m.group(2).replace(old, new) + m.group(3)
        return WT.sub(sub, xml), total

    return xml, 0


def cross_run_hint(xml, old):
    """0 命中时给出诊断：把含 old 的段落整段 <w:t> 原文列出来，方便直接抄进 spec"""
    hits = []
    for p in re.findall(r"<w:p\b.*?</w:p>", xml, re.S):
        nodes = [m[1] for m in WT.findall(p)]
        if old in "".join(nodes):
            hits.append("".join(nodes)[:120])
    return hits[:5]


# ------------------------------------------------------------------ 列宽
def detect_font_pt(path):
    """读模板实际字号（半点）。表格 cell 常不写 rPr，继承 docDefaults/Normal，
    若按想当然的 10.5pt 估算会把日期列算窄 → 依旧断行（2026-11-25 实测踩过）。"""
    try:
        with zipfile.ZipFile(path) as z:
            st = z.read("word/styles.xml").decode("utf-8")
    except Exception:
        return 12.0
    # docDefaults 优先
    m = re.search(r"<w:docDefaults>.*?</w:docDefaults>", st, re.S)
    if m:
        sz = re.search(r'<w:sz w:val="(\d+)"', m.group(0))
        if sz:
            return int(sz.group(1)) / 2.0
    # 其次 Normal 样式
    m = re.search(r'<w:style [^>]*w:styleId="Normal".*?</w:style>', st, re.S)
    if m:
        sz = re.search(r'<w:sz w:val="(\d+)"', m.group(0))
        if sz:
            return int(sz.group(1)) / 2.0
    return 12.0


def text_width_twips(text, font_pt):
    """估算文字宽度：ASCII 半角 0.5em，其余全角 1em"""
    w = 0.0
    for ch in text:
        w += (0.5 if ord(ch) < 128 else 1.0) * font_pt
    return w * 20.0


def grid_cells(xml):
    """按 `<w:tr>` 顺序返回每行的格子文本列表（只用于算宽，不参与改写）"""
    rows = []
    for tr in re.findall(r"<w:tr\b.*?</w:tr>", xml, re.S):
        cells = []
        for tc in re.findall(r"<w:tc>.*?</w:tc>", tr, re.S):
            txt = "".join(re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", tc, re.S))
            cells.append(txt)
        rows.append(cells)
    return rows


def compute_widths(rows, font_pt, total, pad, min_cn_per_line=6):
    """按列算 hard/soft 下限，再按缺口等比填充。返回 widths。

    三层宽度（2026-11-25 某化工集团两次翻车后定型）：
      - **hard**：最长原子串（`2026-11-19`／`1500.00`）+ pad —— 铁律，永不可让，
        让了就在连字符/小数点处断行（坑①）。
      - **soft**：中文列"整行至少 min_cn_per_line 个字"（默认 6）+ pad —— 理想值，
        防止长单位名被压成每行 4 字的竖条（15 字公司名 → 4 行）。
      - **want**：整段单行宽度 —— 只在空间富余时满足。
    若 sum(soft) > total，不硬压，而是以 hard 为底、按 (soft-hard) 比例分配剩余，
    避免"某列占用过多导致别的列跌破 hard"。
    """
    ncol = max(len(r) for r in rows)
    hard, soft, wants = [0.0] * ncol, [0.0] * ncol, [0.0] * ncol
    for ri, r in enumerate(rows):
        if len(r) == 1:          # 合计行（跨列合并），不参与列宽
            continue
        # 表头可以折（"是否/退回/总部"），不该按正文的每行字数去要宽度，
        # 否则"是否退回总部"6 字会吃掉长项目名/单位名的空间。
        cap = 3 if ri == 0 else min_cn_per_line
        for i, txt in enumerate(r):
            if not txt.strip():
                continue
            atoms = ATOMIC.findall(txt)
            h = max([text_width_twips(a, font_pt) for a in atoms] + [font_pt * 20]) + pad
            cn = sum(1 for ch in txt if ord(ch) >= 128)
            s = max(h, min(cn, cap) * font_pt * 20 + pad) if cn else h
            hard[i] = max(hard[i], h)
            soft[i] = max(soft[i], s)
            wants[i] = max(wants[i], text_width_twips(txt, font_pt) + pad)

    sum_hard, sum_soft = sum(hard), sum(soft)
    if sum_soft <= total:                       # 宽裕：先满足 soft，余量按 want 分
        widths = list(soft)
        extra = total - sum_soft
        needs = [max(0.0, wants[i] - soft[i]) for i in range(ncol)]
        widths = _fill(widths, needs, extra)
    else:                                       # 紧张：hard 保底，余量按 soft-hard 分
        widths = list(hard)
        extra = max(0.0, total - sum_hard)
        needs = [max(0.0, soft[i] - hard[i]) for i in range(ncol)]
        widths = _fill(widths, needs, extra)

    out = [int(w) for w in widths]
    out[-1] += total - sum(out)                 # 余数补末列，保证总宽精确
    return out


def _fill(widths, needs, extra):
    """按需等比填充，单列不超过其 need；填不完的余量给 need 最大（通常是长中文列）"""
    widths = list(widths)
    needs = list(needs)
    for _ in range(40):
        active = [i for i in range(len(widths)) if needs[i] > 0.5]
        if not active or extra <= 0.5:
            break
        tot = sum(needs[i] for i in active)
        if tot <= extra:
            for i in active:
                widths[i] += needs[i]
                needs[i] = 0.0
            extra -= tot
        else:
            for i in active:
                give = extra * needs[i] / tot
                widths[i] += give
                needs[i] -= give
            extra = 0.0
    if extra > 0.5 and widths:
        k = max(range(len(widths)), key=lambda i: needs[i] if needs else 0)
        widths[k] += extra
    return widths


def apply_table_layout(xml, widths, total, dry_run=False):
    """置固定布局 + 逐格 tcW(dxa)。返回 (新xml, 报告)"""
    rep = {"widths": widths, "total": total, "fixed_layout": False, "tcw_set": 0}

    # 表格总宽写成 total(dxa) + 固定布局。模板可能本来就是 fixed（改过一轮的产物），
    # 此时也要把 tblW 校正到 total，否则列宽之和与表宽不一致会被渲染器二次分配。
    tblw = re.compile(r'<w:tblW w:w="\d+" w:type="(?:auto|dxa)"/>')
    if tblw.search(xml):
        xml = tblw.sub('<w:tblW w:w="%d" w:type="dxa"/>' % total, xml, count=1)
    if '<w:tblLayout w:type="fixed"/>' in xml:
        rep["fixed_layout"] = True
    else:
        xml = xml.replace('<w:tblPr>', '<w:tblPr><w:tblLayout w:type="fixed"/>', 1)
        rep["fixed_layout"] = True

    # gridCol 同步（固定布局下 gridCol 与 tcW 需一致，否则部分渲染器按 gridCol 走）
    grid = "<w:tblGrid>" + "".join('<w:gridCol w:w="%d"/>' % w for w in widths) + "</w:tblGrid>"
    xml = re.sub(r"<w:tblGrid>.*?</w:tblGrid>", grid, xml, count=1, flags=re.S)

    # 逐格定宽：按出现顺序铺；合并格（gridSpan）宽度按跨的列求和
    seq = []
    for tr in re.findall(r"<w:tr\b.*?</w:tr>", xml, re.S):
        cells = re.findall(r"<w:tc>.*?</w:tc>", tr, re.S)
        idx = 0
        for tc in cells:
            span = re.search(r'<w:gridSpan w:val="(\d+)"', tc)
            k = int(span.group(1)) if span else 1
            seq.append(sum(widths[idx:idx + k]))
            idx += k

    counter = {"i": 0}
    # 铁律：模板里的 tcW 常常已经是**具体 dxa**（不是 auto）。只匹配 auto 会让
    # spec.table.widths 静默失效——固定布局下 Word 以 tcW 为准，gridCol 改了也没用
    # （2026-11-25 实测：gridCol 改成 2180 后 PDF 里公司名还是每行 4 个字）。
    any_tcw = re.compile(r'<w:tcW w:w="\d+" w:type="dxa"/>')

    def sub_tcw(m):
        if counter["i"] >= len(seq):
            return m.group(0)
        w = seq[counter["i"]]
        counter["i"] += 1
        rep["tcw_set"] += 1
        return '<w:tcW w:w="%d" w:type="dxa"/>' % w

    xml = any_tcw.sub(sub_tcw, xml)
    rep["cells_expected"] = len(seq)
    return xml, rep


# ------------------------------------------------------------------ PDF 实测
def export_pdf(docx_path, pdf_path):
    try:
        import win32com.client as win32
    except Exception:
        return None
    if os.path.exists(pdf_path):
        try:
            os.remove(pdf_path)
        except OSError:
            pass
    for mode in ("dynamic", "gencache"):
        word = None
        try:
            word = (win32.Dispatch("Word.Application") if mode == "dynamic"
                    else win32.gencache.EnsureDispatch("Word.Application"))
            word.Visible = False
            try:
                word.DisplayAlerts = 0
            except Exception:
                pass
            d = word.Documents.Open(os.path.abspath(docx_path))
            d.SaveAs(os.path.abspath(pdf_path), FileFormat=17)
            pages = d.ComputeStatistics(2)
            d.Close(0)
            return pages
        except Exception as e:
            print("PDF_EXPORT_FAILED(%s) %s" % (mode, e))
        finally:
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
    return None


def check_pdf(pdf_path, must, forbid):
    """坑①的硬证据：PDF 文本里日期/金额被换行切断"""
    try:
        import pymupdf
    except Exception:
        return {"note": "未装 pymupdf，跳过 PDF 校验", "ok": True}

    d = pymupdf.open(pdf_path)
    text = "\n".join(p.get_text() for p in d)
    res = {"pages": len(d), "ok": True, "fail": [], "warn": []}
    if d.page_count > 2:
        res["fail"].append("页数 %d > 2，表格式往来函应一页" % d.page_count)
    for label, rx in (("日期", DATE_BREAK), ("金额", AMOUNT_BREAK)):
        hits = [m.group(0).replace("\n", "⏎") for m in rx.finditer(text)]
        if hits:
            res["fail"].append("%s被换行切断：%s（把表格改成固定布局并按原子串定宽可消除）"
                               % (label, hits[:4]))
    # 中文长词会被表格换行切开（"某某城投集团" 断成 "某某城投"/"集团"），
    # 直接查原文会误报"缺词" → must/forbid 一律在**去空白归一化**文本上比对。
    flat = re.sub(r"\s+", "", text)
    miss = [w for w in (must or []) if w not in text and w not in flat]
    hit = [w for w in (forbid or []) if w in text or w in flat]
    if miss:
        res["fail"].append("缺少必含词：%s" % miss)
    if hit:
        res["fail"].append("残留禁用词：%s" % hit)
    res["ok"] = not res["fail"]
    return res


# ------------------------------------------------------------------ 主流程
def main():
    ap = argparse.ArgumentParser(description="表格式往来函换内容（保留红章与版式）")
    ap.add_argument("--spec", required=True, help="spec.json 路径或内联 JSON")
    ap.add_argument("--out", default="", help="覆盖 spec.out")
    ap.add_argument("--dry-run", action="store_true", help="只核对替换点，不落盘")
    ap.add_argument("--no-pdf", action="store_true", help="不导 PDF 做断行校验")
    a = ap.parse_args()

    spec = a.spec if a.spec.strip().startswith("{") else None
    if spec:
        spec = json.loads(spec)
    else:
        with open(a.spec, encoding="utf-8-sig") as f:
            spec = json.load(f)

    tpl = spec["template"]
    out = a.out or spec.get("out")
    if not os.path.isfile(tpl):
        raise SystemExit("模板不存在：%s" % tpl)

    xml = read_doc_xml(tpl)
    xml_orig = xml
    rep = {"template": tpl, "out": out, "repl": [], "fail": [], "warn": []}

    # 1) 文字替换（命中数必须精确）
    for r in spec.get("repl", []):
        xml, cnt = replace_wt(xml, r["old"], r["new"])
        expect = r.get("count", 1)
        ok = (cnt == expect)
        rep["repl"].append({"old": r["old"][:40], "new": r["new"][:40],
                            "hits": cnt, "expect": expect, "ok": ok})
        if not ok:
            msg = "替换命中数不符：%s 命中%d 期望%d" % (r["old"][:30], cnt, expect)
            hint = cross_run_hint(xml, r["old"]) if cnt == 0 else []
            if hint:
                msg += "（该文本跨 run，请整段传 <w:t> 原文，候选：%s）" % " | ".join(h[:60] for h in hint[:2])
            rep["fail"].append(msg)
    if rep["fail"]:
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        sys.exit(2)

    # 2) 表格列宽
    tcfg = spec.get("table", {}) or {}
    font_pt = float(tcfg.get("font_pt") or detect_font_pt(tpl))
    rep["font_pt_detected"] = font_pt
    pad = int(tcfg.get("min_pad_twips", 240))
    total = int(tcfg.get("total_twips", DEFAULT_TOTAL))
    if tcfg.get("widths"):
        widths = list(tcfg["widths"])
        if sum(widths) != total:
            rep["warn"].append("给定 widths 合计 %d != total %d，已按 total 归一"
                               % (sum(widths), total))
            k = total / sum(widths)
            widths = [int(w * k) for w in widths]
            widths[-1] += total - sum(widths)
    else:
        widths = compute_widths(grid_cells(xml), font_pt, total, pad,
                                int(tcfg.get("min_cn_per_line", 6)))
    xml, trep = apply_table_layout(xml, widths, total)
    rep["table"] = trep

    # 列宽体检：每列实际能放几个中文（目检依据）。< 5 字/行 说明被压成竖条，
    # 必须回头调 widths 或减小 min_cn_per_line，别等导 PDF 才发现。
    rows_now = grid_cells(xml)
    ncol = max(len(r) for r in rows_now)
    diag = []
    for i in range(ncol):
        w = widths[i] if i < len(widths) else 0
        cpl = round((w - pad) / (font_pt * 20.0), 1)
        # 只看数据行：表头本来就允许折（"是否/退回/总部"），拿表头算会天天误报
        longest = max([sum(1 for ch in r[i] if ord(ch) >= 128)
                       for r in rows_now[1:] if len(r) == ncol] + [0])
        diag.append({"col": i + 1, "width": w, "cn_per_line": cpl, "longest_cn": longest})
        if longest >= 6 and cpl < 5:
            rep["warn"].append("第%d列宽 %d 只够每行 %.1f 个中文，长文本会被压成竖条"
                               % (i + 1, w, cpl))
    trep["per_col"] = diag

    # 3) 红章零改动（字节级）
    a0, a1 = seal_anchor(xml_orig), seal_anchor(xml)
    rep["seal_unchanged"] = (a0 is not None and a0 == a1)
    if not rep["seal_unchanged"]:
        rep["fail"].append("红章锚点被改动（铁律：章图尺寸/位置一律不动）")

    if a.dry_run:
        rep["dry_run"] = True
        rep["ok"] = not rep["fail"]
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        sys.exit(0 if rep["ok"] else 2)

    if not out:
        raise SystemExit("缺少 --out（或 spec.out）")
    write_doc_xml(tpl, out, xml)
    rep["saved"] = out

    # 4) PDF 实测
    chk = spec.get("checks", {}) or {}
    if not a.no_pdf:
        pdf = os.path.splitext(out)[0] + ".pdf"
        export_pdf(out, pdf)
        if os.path.exists(pdf):
            pres = check_pdf(pdf, chk.get("must"), chk.get("forbid"))
            rep["pdf"] = pres
            rep["pdf_path"] = pdf
            rep["fail"] += pres.get("fail", [])
            rep["warn"] += pres.get("warn", [])

    rep["ok"] = not rep["fail"]
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    print("REPORT_JSON " + json.dumps(rep, ensure_ascii=False))
    sys.exit(0 if rep["ok"] else 2)


if __name__ == "__main__":
    main()
