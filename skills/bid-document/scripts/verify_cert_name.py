#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_cert_name.py — 证书串人核验：逐张 OCR「持证人姓名」与所在人员小节标题比对。

为什么必须工具化（2026-11 血泪，本项目连续踩三次）：
  1. 张三位置放的是**李四**的资产评估师证书（编号 47XXXXXX vs 44XXXXXX）；
  2. 王五贴的是**见习**执业会员证，标题却印「正式执业」；
  3. 某员工「②土地估价师」位置放的是**房地产估价师**证书。

  三次的共同特征：**图片尺寸全都正常**（宽高比 0.6~0.9，看着像 A4 竖版会员证），
  所以「按尺寸校验」的脚本全过，只有逐张 OCR 姓名才查得出来。
  人工 OCR 14 人 × 4 类 = 56 张，一次 8~10 分钟且易漏，必须工具化。

判定逻辑：
  1. 按 body 顶层元素切「人员小节」：以 `姓名（职务）` 段落为界，直到下一个同样格式段落；
  2. 小节内每张图按宽高比+r 分类（竖版 0.55~0.90 视为证书类，横版 1.25~2.0 视为身份证/社保）；
  3. 对证书类图 OCR，抽取「姓名」「会员姓名」「持证人」「姓名:」等字段；
  4. 与本节标题姓名比对，输出 OK / 串人 / 无法识别。
  5. 额外抽取证书类型关键词（正式执业/见习执业/土地估价师资格证书/房地产估价师），
     与紧邻上文小标题（①②③④ 那行）比对，抓「标题写土估、图是房估」这类错配。

用法：
  # 先摸结构：看会切出哪些人、每人几张图
  python verify_cert_name.py --doc 投标文件.docx --list

  # 全量核验（默认只 OCR 竖版证书类图，约 3~5s/张）
  python verify_cert_name.py --doc 投标文件.docx

  # 只查指定人
  python verify_cert_name.py --doc 投标文件.docx --names 张三 王五

  # 导出问题图便于目检
  python verify_cert_name.py --doc 投标文件.docx --out _cert_audit

输出：控制台表格 + JSON 摘要（REPORT_JSON 行）。
只读源 docx，不修改任何原件。
"""
import argparse
import io
import json
import os
import re
import sys
import tempfile

_seq_counter = [0]


def _seq():
    _seq_counter[0] += 1
    return _seq_counter[0]


sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

# 人员小节标题：姓名（职务）
HEAD_RE = re.compile(r"^([\u4e00-\u9fff]{2,4})[（(]([^）)]{1,24})[）)]\s*$")
# 证书小标题：①②③④ 开头
SUB_RE = re.compile(r"^[①②③④⑤⑥⑦⑧⑨]")
# 人员小节终止标志：附件标题 / 一级二级编号标题 / 长正文段（本项目全为 Normal 样式，
# 只能靠文本特征判边界，否则最后一人会把后面所有章节的图都吞进来）
STOP_RE = re.compile(r"^(附件[一二三四五六七八九十]+|[一二三四五六七八九十]+、|第[一二三四五六七八九十]+部分)")
BODY_LEN = 60

# OCR 姓名提取（**只用于报告"图上实际是谁"**，判定本身靠"预期姓名是否出现在文本里"）
# 证书版式把字段挤成一行："会员姓名：张三证件号码：650104…"，
# 所以不能写 `([\u4e00-\u9fff]{2,4})(?=[^汉字])`——"证"是汉字，前瞻必失败（张三曾因此判不出）。
# 做法：贪心取 2~4 汉字，再削掉粘连后缀。
NAME_PATS = [
    re.compile(r"会员姓名[:：]?\s*([\u4e00-\u9fff]{2,6})"),
    re.compile(r"姓\s*名[:：]?\s*([\u4e00-\u9fff]{2,6})"),
]
NAME_SUFFIX = ("证件号码", "证件", "证书", "编号", "号码", "性别", "有效期",
               "会员", "执业", "所在", "机构", "年检", "职业", "资格")
# 非人名词黑名单（命中即说明抓到的是字段名，不是人名）
NOT_NAME = {"印鉴", "签名", "签字", "盖章", "审核", "制表", "填表", "复核", "经办",
            "本人", "持证", "证书", "姓名", "性别", "民族", "出生", "日期", "号码",
            "单位", "机构", "职务", "职称", "学历", "专业", "备注", "序号", "合计"}
NO_PATS = [
    re.compile(r"会员编号[:：]?\s*(\d{6,12})"),
    re.compile(r"证书编号[:：]?\s*([0-9A-Za-z]{6,24})"),
    re.compile(r"管理号[:：]?\s*(\d{8,24})"),
    re.compile(r"注册号[:：]?\s*(\d{6,16})"),
]

CERT_TYPE_KWS = [
    ("正式执业会员证书", ["正式执业会员证书"]),
    ("见习执业会员证书", ["见习执业会员证书"]),
    ("土地估价师资格证书", ["具备土地估价师资格", "土地估价师资格证书"]),
    ("房地产估价师职业资格证书", ["房地产估价师职业资格", "取得房地产估价师职业资格"]),
    ("房地产估价师注册证书", ["房地产估价师注册证书", "注册证书"]),
]


def classify_ratio(w, h):
    """按宽高比粗分（仅用于决定要不要 OCR，不作结论）。"""
    r = w / h if h else 0
    if 0.55 <= r <= 0.95:
        return "竖版证书"
    if 1.20 <= r <= 2.05:
        return "横版证件"
    return "其他"


def iter_person_sections(docx_path):
    """产出 (序号, 姓名, 职务, 起始段索引, [(段索引, 小标题, media_blob, w, h), ...])"""
    import docx
    from docx.oxml.ns import qn
    from PIL import Image

    d = docx.Document(docx_path)
    P = d.paragraphs
    NSR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

    heads = []
    for i, p in enumerate(P):
        if p.style.name.lower().startswith("toc"):
            continue
        t = p.text.strip()
        if "\t" in p.text:          # 目录行带制表位，排除
            continue
        m = HEAD_RE.match(t)
        if m:
            heads.append((i, m.group(1), m.group(2)))

    out = []
    for k, (start, name, duty) in enumerate(heads):
        end = heads[k + 1][0] if k + 1 < len(heads) else len(P)
        sub = ""
        imgs = []
        for i in range(start + 1, min(end, len(P))):
            p = P[i]
            # 遇到 1~2 级标题即认为人员小节结束（否则最后一人会吞掉后面所有章节的图）
            try:
                lvl = p.style.name
                if lvl.startswith("Heading 1") or lvl.startswith("Heading 2"):
                    break
            except Exception:
                pass
            t = p.text.strip()
            # 文本特征兜底（本项目全 Normal 样式）：附件/一、/第X部分 即结束。
            # 注意：**不能**用"长段落"当终止条件——证书下方的"注：同前…"说明常有 80+ 字，
            # 会被误判为正文而把本节后半截（③④）整块丢掉（林榕/梁天齐只识别出 2 张即此因）。
            if STOP_RE.match(t):
                break
            if SUB_RE.match(t):
                sub = t
                continue
            for blip in p._p.iter(NS + "blip"):
                rid = blip.get(NSR + "embed")
                if not rid:
                    continue
                try:
                    blob = d.part.related_parts[rid].blob
                except KeyError:
                    continue
                try:
                    im = Image.open(io.BytesIO(blob))
                    w, h = im.size
                except Exception:
                    continue
                if min(w, h) < 200:      # 图标/小印章
                    continue
                imgs.append((i, sub, blob, w, h))
        if imgs:
            out.append((k + 1, name, duty, start, imgs))
    return out


# OCR 形近字容错：证件扫描件常把生僻字少一笔/多一笔。
# 实测"庾某"被 OCR 成"庚某"（庾/庚 只差一点），若不做容错会误报"无法识别"，
# 逼着人工去翻——真串人的案子反而被这种噪音淹没。
HOMOGLYPH = {
    "庾": "庚", "庚": "庾", "吴": "昊", "昊": "吴",
    "堃": "坤", "坤": "堃", "淼": "森", "焱": "炎", "鑫": "金",
    "祎": "袆", "袆": "祎", "玥": "明", "頔": "硕", "喆": "哲",
    # 实测高频（扫描件字细/压缩后极易混）：
    "涛": "涯", "涯": "涛", "晓": "晓", "慧": "惠", "惠": "慧",
    "琳": "林", "林": "琳", "斌": "彬", "彬": "斌", "静": "净",
    "磊": "磊", "峰": "锋", "锋": "峰", "杰": "杰", "宁": "宇",
    "丽": "莉", "莉": "丽", "敏": "敏", "强": "疆", "军": "君",
    "明": "朋", "华": "毕", "芳": "芬", "芬": "芳", "燕": "艳",
    "艳": "燕", "霞": "露", "玲": "铃", "红": "虹", "虹": "红",
}


def name_in_text(name, text):
    """姓名是否出现在 OCR 全文里（含形近字容错）。"""
    if not name or not text:
        return False
    if name in text:
        return True
    # 逐字替换成形近字再试一次（只换有映射的字，避免误伤）
    alt = "".join(HOMOGLYPH.get(c, c) for c in name)
    if alt != name and alt in text:
        return True
    # 逐字容错：姓名每个字都允许是"本身或其形近字"
    import re as _re
    pat = "".join("[%s%s]" % (c, HOMOGLYPH[c]) if c in HOMOGLYPH else _re.escape(c)
                  for c in name)
    return bool(_re.search(pat, text))


def ocr_fields(blob, name=""):
    """OCR 单图，返回 (姓名, 编号, 证书类型, 全文)。

    传入 name 时启用**分区重试兜底**：房估注册证这类版式姓名印在右侧细栏、
    字体又细，整图 OCR 常整段漏掉（实测张三①房估证，全图 OCR 完全没有"张三"二字）。
    此时把图切成 4 块分别 OCR，任一区块命中预期姓名即算识别成功。
    """
    from rapidocr_onnxruntime import RapidOCR
    global _OCR
    try:
        _OCR
    except NameError:
        _OCR = RapidOCR()
    from PIL import Image
    im = Image.open(io.BytesIO(blob)).convert("RGB")
    # 长边压到 2200 以内，兼顾速度与识别率
    if max(im.size) > 2200:
        rr = 2200 / max(im.size)
        im = im.resize((int(im.width * rr), int(im.height * rr)), Image.LANCZOS)
    # 临时文件写进系统临时目录并用唯一名，避免：
    # ① 落在投标文件目录里被 safe-delete 策略拦截（"_vercert_tmp.png 批量删除需确认" 曾直接中断全量核验）；
    # ② 多进程并发同名互踩。
    tmp = os.path.join(tempfile.gettempdir(), "vercert_%d_%d.png" % (os.getpid(), _seq()))
    im.save(tmp)
    try:
        res, _ = _OCR(tmp)
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    txt = "".join(x[1] for x in res).replace(" ", "") if res else ""

    # 分区重试兜底：整图没读到预期姓名时，切成 4 块分别 OCR 再拼起来。
    # 房估注册证的姓名印在右侧细栏、字细，整图 OCR 会整段跳过（张三①即此）。
    if name and not name_in_text(name, txt):
        try:
            W_, H_ = im.size
            boxes = [(0, 0, W_ // 2, H_ // 2), (W_ // 2, 0, W_, H_ // 2),
                     (0, H_ // 2, W_ // 2, H_), (W_ // 2, H_ // 2, W_, H_)]
            extra = []
            for bi, bx in enumerate(boxes):
                crop = im.crop(bx)
                crop = crop.resize((crop.width * 2, crop.height * 2), Image.LANCZOS)
                t2 = os.path.join(tempfile.gettempdir(),
                                  "vercert_c%d_%d_%d.png" % (os.getpid(), _seq(), bi))
                crop.save(t2)
                try:
                    r2, _ = _OCR(t2)
                finally:
                    try:
                        os.remove(t2)
                    except OSError:
                        pass
                if r2:
                    extra.append("".join(x[1] for x in r2).replace(" ", ""))
            if extra:
                txt = txt + "\n" + "\n".join(extra)
        except Exception:
            pass

    nm = ""
    for pat in NAME_PATS:
        m = pat.search(txt)
        if m:
            nm = m.group(1)
            break
    # 削掉 OCR 粘连的字段名尾部：从首个字段词起整段截断
    # （"王五证件号"→"王五"、"张三社保电脑"→"张三"）
    nm = re.split(r"证件|证书|社保|电脑|号码|编号|所在|机构|年检|职业|资格|会员|执业|性别|有效期",
                  nm)[0]
    # 命中的是字段名本身（印鉴/签名/审核…）→ 不是姓名，作废
    if nm in NOT_NAME or len(nm) < 2:
        nm = ""
    no = ""
    for pat in NO_PATS:
        m = pat.search(txt)
        if m:
            no = m.group(1)
            break
    ctype = ""
    for label, kws in CERT_TYPE_KWS:
        if any(k in txt for k in kws):
            ctype = label
            break
    # 全文都返回：判定要用"预期姓名是否出现"，截断 200 字会把姓名截掉
    return nm, no, ctype, txt


def type_conflict(sub_title, ctype):
    """小标题写的证书类型 与 图上实际类型 是否冲突。返回冲突说明或空串。"""
    if not sub_title or not ctype:
        return ""
    s = sub_title
    # 标题写"土地估价师"但图是房地产估价师类 → 冲突（合并证是合法的，但要提示）
    if "土地估价师" in s and "房地产估价师" in ctype:
        return "标题写土估、图为房估类（**合并证属正常**，老证才算真错）"
    if "房地产估价师" in s and "土地估价师" in ctype:
        return "标题写房估、图为土估证"
    if "资产评估师" in s and "执业会员" not in ctype:
        return "标题写资评、图非协会会员证"
    if "执业会员" in ctype:
        if "见习" in ctype and "见习" not in s:
            return "图为见习证、标题未标见习（易被判资格不足）"
        if "正式" in ctype and "见习" in s:
            return "图为正式证、标题写见习（浪费资格）"
    return ""


def main():
    ap = argparse.ArgumentParser(description="证书串人核验：OCR 姓名比对人员小节标题")
    ap.add_argument("--doc", required=True, help="投标文件 docx")
    ap.add_argument("--names", nargs="*", default=[], help="只查这些人")
    ap.add_argument("--list", action="store_true", help="只列结构不 OCR")
    ap.add_argument("--out", default="", help="问题图导出目录")
    ap.add_argument("--all", action="store_true", help="连横版证件也 OCR（默认跳过）")
    args = ap.parse_args()

    if not os.path.isfile(args.doc):
        print("文件不存在:", args.doc)
        return 2

    secs = iter_person_sections(args.doc)
    print("切出人员小节: %d 个" % len(secs))
    if args.list:
        for no, name, duty, start, imgs in secs:
            print("  %2d %-6s %-16s 段%-5d 图%d张" % (no, name, duty, start, len(imgs)))
        print(json.dumps({"sections": len(secs)}, ensure_ascii=False))
        return 0

    if args.names:
        secs = [s for s in secs if s[1] in args.names]
        if not secs:
            print("未匹配到指定人员")
            return 2

    if args.out:
        os.makedirs(args.out, exist_ok=True)

    problems = []
    total = checked = 0
    print()
    print("%-6s %-28s %-8s %-4s %-12s %s" % ("姓名", "小标题", "图上姓名", "结论", "编号", "备注"))
    print("-" * 104)

    for no, name, duty, start, imgs in secs:
        for idx, (pi, sub, blob, w, h) in enumerate(imgs, 1):
            total += 1
            kind = classify_ratio(w, h)
            # 选择哪些图必须 OCR（默认省时的同时不能漏关键项）：
            #   ✅ 竖版证书（资评会员证 r≈0.71）
            #   ✅ 横版证书（**房估注册证/土估资格证 r≈1.37**——某员工的土估错配就出在这，
            #      早期版本只查竖版导致 ①② 两类全部漏检，实测 29/56）
            #   ✅ 社保图（任何比例）
            #   ❌ 只跳过横版"小图"（身份证 r≈1.5 且短边<600）
            # **按小标题判断该不该查，比按尺寸可靠**：
            # 小标题写"① 房地产估价师注册证书"就是证书，哪怕原图只有 696×498（短边<600），
            # 早期按"小图跳过"规则把它误当身份证漏掉了（某员工①房估证即此）。
            is_social = ("社会保险" in sub) or ("社保" in sub)
            is_cert_slot = bool(SUB_RE.match(sub)) and ("证书" in sub)
            if not (is_cert_slot or is_social or args.all):
                continue
            checked += 1
            nm, no_, ctype, raw = ocr_fields(blob, name)
            # **判定用"预期姓名是否出现在全文"**，比字段提取稳得多：
            # 证书版式各异（会员证/资格证/社保表/注册证），但持证人姓名必然印在图上。
            expect_hit = name_in_text(name, raw) if len(raw) >= 40 else False
            if expect_hit:
                verdict, note = "OK", ""
            elif nm:
                verdict = "★串人"
                note = "图上为 %s" % nm
                problems.append({"name": name, "para": pi, "sub": sub,
                                 "verdict": verdict, "ocr_name": nm,
                                 "cert_type": ctype, "file": ""})
            else:
                verdict = "无法识别"
                note = "需目检"
                problems.append({"name": name, "para": pi, "sub": sub,
                                 "verdict": verdict, "ocr_name": "",
                                 "cert_type": ctype, "file": ""})

            tc = type_conflict(sub, ctype)
            if tc:
                note = (note + "；" if note else "") + tc
                if "合并证属正常" not in tc:
                    problems.append({"name": name, "para": pi, "sub": sub,
                                     "verdict": "类型错配", "ocr_name": nm,
                                     "cert_type": ctype, "note": tc, "file": ""})

            if args.out and verdict != "OK":
                fn = os.path.join(args.out, "%s_%s_%d.png" % (name, sub[:6] or "x", pi))
                with open(fn, "wb") as f:
                    f.write(blob)
                problems[-1]["file"] = fn if problems else ""

            print("%-6s %-28s %-8s %-4s %-12s %s"
                  % (name, (sub or "(无小标题)")[:26], nm or "-", verdict, no_ or "-", note[:40]))

    print("-" * 104)
    print("共 %d 张图，实际核验 %d 张（竖版证书类）" % (total, checked))
    hard = [p for p in problems if p["verdict"] in ("★串人", "类型错配")]
    soft = [p for p in problems if p["verdict"] == "无法识别"]
    if hard:
        print("\n❌ 硬问题 %d 处（必须改）：" % len(hard))
        for p in hard:
            print("   %-6s %-26s %s %s" % (p["name"], p["sub"][:24], p["verdict"],
                                           p.get("note") or p.get("ocr_name")))
    if soft:
        print("\n⚠ 无法识别 %d 处（需人工目检）：" % len(soft))
        for p in soft:
            print("   %-6s %-26s 段%d" % (p["name"], p["sub"][:24], p["para"]))
    if not hard and not soft:
        print("\n✅ 全部通过：证书姓名与人员小节一一对应，无错配。")

    print("\nREPORT_JSON " + json.dumps(
        {"total": total, "checked": checked,
         "hard": len(hard), "soft": len(soft), "problems": problems},
        ensure_ascii=False))
    return 0 if not hard else 1


if __name__ == "__main__":
    sys.exit(main())
