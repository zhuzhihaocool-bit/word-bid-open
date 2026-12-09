# -*- coding: utf-8 -*-
"""
consistency_check.py — 投标文件改版后一致性核查（只读，不修改文件）

专治「改版后顾此失彼」：加人/加节/删段/换图之后，alary 检查那些
validate_doc 不覆盖、但评委一眼就看得到的前后矛盾。

与 validate_doc.py 的分工：
  validate_doc.py      → must/forbidden/空白/占位符（"该有的有没有"）
  consistency_check.py → 数量、序号、口径、图文一致性（"前后对不对得上"）

用法:
  python consistency_check.py --doc <docx> [--pdf <pdf>] [--expect 人数=N] [--report r.json]

内置检查（无需配置即可跑）:
  A. 数量口径冲突：同一份文件里出现多个"共 N 人/配备人员 N 名"等总人数表述且数值不同
  B. 序号连续性：同级小标题 "1. 2. 3." 是否连续、有无重号跳号
  C. 绝对化承诺：搜"一人不加/不增不减/固定 N 人"类表述，若与 --expect 人数矛盾则报
  D. 图片长宽比：正文图片的显示宽高比与源图比例偏差 >10% 判变形（需 PDF 或 media）
  E. 页数/页码：给了 --pdf 时校验页脚页码连续性
  F. 表格行数对照：人员类表格的行数应与人员名单条数一致

退出码: 0=无问题；1=有警告；2=有严重问题
"""
import argparse
import json
import re
import sys
import zipfile
from collections import Counter, defaultdict

try:
    import docx
except ImportError:
    print("需要 python-docx：pip install python-docx")
    sys.exit(2)


# ---------- 文本遍历 ----------
def iter_text(d):
    """遍历全部段落与表格单元格，产出 (locator, text, kind)"""
    for i, p in enumerate(d.paragraphs):
        if p.text.strip():
            yield ("P%d" % i, p.text.strip(), "para")
    for ti, t in enumerate(d.tables):
        for ri, r in enumerate(t.rows):
            seen = set()
            for ci, c in enumerate(r.cells):
                key = id(c._tc)
                if key in seen:      # 合并单元格会重复返回同一 tc
                    continue
                seen.add(key)
                txt = c.text.strip()
                if txt:
                    yield ("T%d.%d.%d" % (ti, ri, ci), txt, "cell")


# ---------- A. 总人数口径 ----------
# 只抓"总人数"语义的表述，刻意收紧，避免把"4个组共8人""核心5人"这类分组人数算进来
TOTAL_PATTERNS = [
    re.compile(r"(?:投入的作业与管理人力共|投入人力共|三级共|配备人员|全体)\s*(\d{1,3})\s*(?:名|人)"),
    re.compile(r"(\d{1,3})\s*人(?:完整投入|全部投入|全部到位)"),
    re.compile(r"配置的\s*(\d{1,3})\s*人"),
    re.compile(r"(?:合计|共计)\s*(\d{1,3})\s*人"),
]
# 明确的"分组/子集"上下文，命中则不计入总人数
GROUP_CTX = re.compile(r"(下设|组共|核心人员|值班|共\s*\d+\s*人按月|含备选)")
# "合计 N 人"前面若紧邻"服务人员/负责人"清单，是"负责人+服务人员"口径（不含备选），属正确写法
SUBSUM_CTX = re.compile(r"(负责人\s*\d+\s*名|服务人员\s*\d+\s*名)[^。；]{0,40}$")


def check_totals(d, expect_total=None):
    """抓所有"总人数"表述，看是否互相矛盾"""
    found = defaultdict(list)
    for loc, txt, kind in iter_text(d):
        for pat in TOTAL_PATTERNS:
            for m in pat.finditer(txt):
                n = int(m.group(1))
                if not (1 <= n <= 200):
                    continue
                s, e = m.span()
                ctx = txt[max(0, s - 12):min(len(txt), e + 8)]
                if GROUP_CTX.search(ctx):
                    continue
                # "负责人1名…服务人员8名…合计9人" = 负责人+服务人员口径，非总人数，跳过
                pre = txt[:s]
                if m.group(0).startswith(("合计", "共计")) and SUBSUM_CTX.search(pre):
                    continue
                found[n].append((loc, txt[:80]))
    issues, warns = [], []
    vals = sorted(found)
    if len(vals) >= 2:
        # 只比较"接近最大值"的那些（分组人数通常远小于总数）
        mx = max(vals)
        big = [v for v in vals if v >= mx * 0.6]
        if len(set(big)) > 1:
            detail = "；".join("%d人×%d处(如%s)" % (v, len(found[v]), found[v][0][0])
                               for v in big)
            issues.append({
                "rule": "A-总人数口径冲突",
                "level": "严重",
                "msg": "总人数表述不一致：" + detail,
                "samples": {v: found[v][:3] for v in big},
            })
    if expect_total:
        if not found.get(expect_total):
            warns.append({"rule": "A-未找到预期人数", "level": "警告",
                          "msg": "未找到「共 %d 人」类表述，请确认人数写法" % expect_total})
        # 报告所有非预期的总人数写法（含被上下文过滤掉的，仅提示）
        for v in vals:
            if v != expect_total and v >= expect_total * 0.6:
                for loc, s in found[v][:3]:
                    warns.append({
                        "rule": "A-与预期人数不符",
                        "level": "警告",
                        "msg": "预期 %d 人，但 %s 处写作 %d 人：%s" % (expect_total, loc, v, s[:60]),
                    })
    return issues, warns, found


# ---------- B. 序号连续性 ----------
NUM_HEAD = re.compile(r"^(\d{1,2})[\.．、]\s*\S")


def _is_bold_head(p):
    """判断段落是否为加粗小标题（1. 2. 3. 这类）——只有加粗的才是同级标题"""
    runs = [r for r in p.runs if r.text.strip()]
    if not runs:
        return False
    return all(r.bold for r in runs if r.text.strip())


def check_numbering(d):
    """只在**同一连续区块**内检查 1. 2. 3. 是否重号。

    关键约束（避免误报）：
      1. 只认**加粗**的 "N. xxx" 段（普通编号条目如"1.评估目的"多为子项，不算同级标题）；
      2. 遇到 Heading、或遇到"（一）（二）"这类次级标题、或编号出现"回退"（如 1,2,3 后又出现 1）
         即认为进入新块，重新计数；
      3. 上一块与下一块之间若夹着 Heading，绝不算同一块。
    """
    issues = []
    blocks = []
    cur = []
    last_no = 0
    for i, p in enumerate(d.paragraphs):
        st = p.style.name or ""
        txt = p.text.strip()
        if st.startswith("Heading"):
            if cur:
                blocks.append(cur)
                cur, last_no = [], 0
            continue
        m = NUM_HEAD.match(txt)
        if not m or not _is_bold_head(p):
            continue
        n = int(m.group(1))
        # 编号回退到 <= 上一次 → 视为新块开始
        if cur and n <= last_no:
            blocks.append(cur)
            cur = []
        cur.append((n, i, txt[:44]))
        last_no = n
    if cur:
        blocks.append(cur)

    for blk in blocks:
        if len(blk) < 3:          # 少于 3 条不予判定，噪音太多
            continue
        nums = [n for n, _, _ in blk]
        dup = [n for n, c in Counter(nums).items() if c > 1]
        if dup:
            detail = []
            for n in sorted(dup):
                locs = ["P%d" % i for nn, i, _ in blk if nn == n]
                detail.append("序号 %d 重复(%s)" % (n, "/".join(locs)))
            issues.append({
                "rule": "B-序号重复",
                "level": "严重",
                "msg": "连续区块内序号重复 —— %s；区块首条：%s"
                       % ("；".join(detail), blk[0][2]),
                "samples": [("P%d" % i, s) for _, i, s in blk],
            })
        srt = sorted(set(nums))
        gap = [x for x in range(srt[0], srt[-1] + 1) if x not in srt]
        if gap and len(blk) >= 3:
            issues.append({
                "rule": "B-序号跳号",
                "level": "警告",
                "msg": "连续区块内缺序号 %s（可能有意省略，请确认）；区块首条：%s"
                       % (gap, blk[0][2]),
            })
    return issues


# ---------- C. 绝对化承诺 ----------
ABS_PATTERNS = [
    (re.compile(r"一人不缺[、，]?\s*一人不加"), "「一人不缺、一人不加」"),
    (re.compile(r"不增不减"), "「不增不减」"),
    (re.compile(r"不减少[、，]?\s*不增加"), "「不减少不增加」"),
    (re.compile(r"(\d{1,3})\s*人(?:名单|名单与证号).{0,10}不变"), "「N 人名单不变」"),
]


def check_absolute(d, expect_total=None):
    issues = []
    for loc, txt, _ in iter_text(d):
        for pat, name in ABS_PATTERNS:
            if pat.search(txt):
                lvl = "严重" if expect_total else "警告"
                msg = "%s 出现在 %s —— 绝对化承诺在人员增减后极易自相矛盾" % (name, loc)
                if expect_total:
                    msg += "（本次应有 %d 人，请确认该表述是否仍成立）" % expect_total
                issues.append({"rule": "C-绝对化承诺", "level": lvl,
                               "msg": msg, "sample": txt[:90]})
    return issues


# ---------- D. 图片长宽比 ----------
def check_image_ratio(doc_path, tol=0.10):
    """比对正文图片的显示宽高比 vs 源图真实比例"""
    issues = []
    try:
        from PIL import Image
        import io as _io
    except ImportError:
        return [{"rule": "D-图片比例", "level": "警告",
                 "msg": "缺少 Pillow，跳过图片比例检查（pip install pillow）"}]

    V = "{urn:schemas-microsoft-com:vml}imagedata"
    R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    EMB = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
    A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
    d = docx.Document(doc_path)
    checked = 0
    for i, p in enumerate(d.paragraphs):
        imgs = list(p._p.iter(V)) + list(p._p.iter(A_BLIP))
        if not imgs:
            continue
        # 取显示尺寸：VML style 或 DrawingML extent
        disp = None
        for el in p._p.iter():
            tag = el.tag.split("}")[-1]
            if tag == "shape":
                st = el.get("style") or ""
                mw = re.search(r"width:([\d.]+)pt", st)
                mh = re.search(r"height:([\d.]+)pt", st)
                if mw and mh:
                    disp = (float(mw.group(1)), float(mh.group(1)))
                    break
            if tag == "extent":
                cx, cy = el.get("cx"), el.get("cy")
                if cx and cy:
                    disp = (int(cx) / 914400 * 72, int(cy) / 914400 * 72)
                    break
        if not disp or disp[0] <= 0:
            continue
        rid = None
        for im in imgs:
            rid = im.get(EMB) or im.get(R_ID)
            if rid:
                break
        if not rid or rid not in d.part.rels:
            continue
        try:
            blob = d.part.rels[rid].target_part.blob
            src = Image.open(_io.BytesIO(blob))
        except Exception:
            continue
        sw, sh = src.size
        if not sw or not sh:
            continue
        src_r, disp_r = sw / sh, disp[0] / disp[1]
        dev = abs(src_r - disp_r) / src_r
        checked += 1
        if dev > tol:
            issues.append({
                "rule": "D-图片变形",
                "level": "严重",
                "msg": "P%d 图片比例偏差 %.0f%%（源图 %dx%d=%.2f，显示 %.1fx%.1fpt=%.2f）→ 会被压扁或拉长"
                       % (i, dev * 100, sw, sh, src_r, disp[0], disp[1], disp_r),
            })
    return [{"rule": "D-图片比例", "level": "信息",
             "msg": "已检查 %d 张图片的比例" % checked}] + issues


# ---------- E. PDF 页码连续性 ----------
def _footer_number(pg):
    """从页脚区取页码数字。兼容三种真实排版：
       ① 纯数字        "12"
       ② 带装饰符      "— 12 —"、"第12页"、"- 12 -"
       ③ 无页码        返回 None（封面/目录页常不编号，属正常）
    取页脚区所有 token 里的整数，优先取**与页序接近**的那个，避免把
    "第 12 页 共 86 页" 里的总页数误当页码。
    """
    h = pg.rect.height
    words = [(w[1], w[4]) for w in pg.get_text("words") if w[1] > h * 0.88]
    nums = []
    for _, t in words:
        for m in re.finditer(r"\d{1,4}", t):
            nums.append(int(m.group()))
    return nums if nums else None


def check_pdf_pages(pdf_path):
    """页码核查。**必须先探测偏移量，不能假定"页脚页码 = 物理页序"。**

    真实项目里页码偏移各不相同（2026-11 实测）：
      - 从封面起连续编号 → 偏移 0（某项目土地 某项目编号）
      - 封面/目录不编号、正文从 1 起编 → 偏移 2~3（某项目农商行：物理 P3 = 页脚 1）
    偏移量由"封面+目录页数"决定，**逐项目不同**，写死 0 会把整册 84 页全部误报。
    正确姿势：先用前若干页的（页脚数字 − 物理页序）取**众数**当偏移，再校验恒定性；
    偏移恒定 = 页码连续（正常），偏移跳变 = 真断号。
    """
    issues = []
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            return [{"rule": "E-页码", "level": "警告", "msg": "缺少 pymupdf，跳过页码检查"}]
    doc = fitz.open(pdf_path)
    n = doc.page_count

    # 逐页取页脚数字（无则 None）
    foot = []
    for i, pg in enumerate(doc):
        nums = _footer_number(pg)
        foot.append(nums)

    # ① 探测偏移量：取 (页脚数字 − 物理页序) 的众数
    deltas = []
    for i, nums in enumerate(foot):
        if not nums:
            continue
        expect = i + 1
        # 每页取最接近"某个合理页码"的数字
        cand = sorted(nums, key=lambda x: abs(x - expect))[0]
        deltas.append(cand - expect)
    from collections import Counter
    offset = Counter(deltas).most_common(1)[0][0] if deltas else 0

    # ② 按偏移量校验
    bad, nopage = [], []
    for i, nums in enumerate(foot):
        expect = i + 1 + offset
        if not nums:
            nopage.append(i + 1)
            continue
        cand = sorted(nums, key=lambda x: abs(x - expect))[0]
        if cand != expect:
            bad.append((i + 1, expect, cand))

    if bad:
        issues.append({
            "rule": "E-页码断号",
            "level": "严重",
            "msg": "探测到页码偏移 %+d 后，仍有 %d 页不符（物理页→应为→实际）：%s"
                   % (offset, len(bad), ["P%d:%d≠%d" % b for b in bad[:15]]),
        })

    # ③ 中段大面积无页码才提示（封面/目录无页码属正常）
    mid = [p for p in nopage if p > 3 and p < n]
    if len(mid) > max(3, n * 0.2):
        issues.append({
            "rule": "E-页码缺失",
            "level": "警告",
            "msg": "中段 %d 页页脚无页码（封面/目录无页码属正常）：%s"
                   % (len(mid), mid[:20]),
        })

    # E2：空白页检测（2026-11-27：刷目录后在目录末条与正文之间生成整页空白）
    # 判据必须"文本空 且 图 0" —— 只看文本会把扫描件页（无文本层）大量误判为空白
    blanks = []
    for i, pg in enumerate(doc):
        body_words = [w[4] for w in pg.get_text("words")
                      if w[1] < pg.rect.height * 0.88]
        if not body_words and len(pg.get_images(full=True)) == 0:
            blanks.append(i + 1)
    if blanks:
        issues.append({
            "rule": "E2-空白页",
            "level": "警告",
            "msg": "检测到 %d 张空白页（正文区无文字且无图）：%s —— 若是刷目录后产生的，"
                   "根因是 TOC 域末尾空段与分节段被顶到下一页；"
                   "解法：把空段 run（含 fldChar end）并入分节段后删空壳段，"
                   "详见 toc-field-traps-and-signature-blanks.md 一之二"
                   % (len(blanks), blanks[:20]),
        })

    return [{"rule": "E-页码", "level": "信息",
             "msg": "PDF 共 %d 页，页码偏移 %+d%s%s" % (
                 n, offset,
                 "，无页脚页码 %d 页" % len(nopage) if nopage else "",
                 "，空白页 %d 张" % len(blanks) if blanks else "")}] + issues


# ---------- F. 人员表格行数对照 ----------
PERSON_TABLE_HINT = ("资格证书", "土地估价师证号", "拟任职务")
NAME_HINTS = ("某某", "赵六", "史晓林", "吴平玉", "胡厚荣", "俞媚", "徐艳慧",
              "岳修恒", "单爱兰", "李四", "杨冰")


def check_person_tables(d):
    """人员类表格行数应彼此一致，且覆盖名单里出现的人"""
    issues = []
    rows_info = []
    for ti, t in enumerate(d.tables):
        hdr = " ".join(c.text.strip() for c in t.rows[0].cells)
        if any(h in hdr for h in PERSON_TABLE_HINT) and "姓名" in hdr:
            # 统计含真实姓名的数据行
            named = []
            for r in t.rows[1:]:
                cells = [c.text.strip() for c in r.cells]
                for h in NAME_HINTS:
                    if any(h == c or h in c for c in cells[:3]):
                        named.append(h)
                        break
            rows_info.append((ti, len(t.rows) - 1, len(named), named))
    if len(rows_info) >= 2:
        counts = {n for _, n, _, _ in rows_info}
        if len(counts) > 1:
            issues.append({
                "rule": "F-人员表行数不一致",
                "level": "严重",
                "msg": "多张人员表格人数不一致 —— " + "；".join(
                    "T%d 有%d行" % (ti, n) for ti, n, _, _ in rows_info),
                "samples": [{"table": ti, "rows": n, "names": nm} for ti, n, _, nm in rows_info],
            })
    return [{"rule": "F-人员表", "level": "信息",
             "msg": "；".join("T%d=%d人" % (ti, n) for ti, n, _, _ in rows_info) or "未识别到人员表"}] + issues


# ---------- G. 文本替换拼接残留（run 级替换的典型事故） ----------
# 2026-11-10 某集团单位项目实测：日期单元格被 Word 拆成 "2026-11-1" + "1" 两个 run，
# run 级 replace("2026-11-11"→"2026-11-09") 只命中前半个 run，产出 "2026-11-091"。
# 同类事故还有：改金额留半位（"12.5万"→"12.50万0"）、改年份留残（"2023年"→"2023年3月年"）、
# 改人名留尾字（"李四"→"张三展"）。这些都不会报错，只能靠模式扫描抓。
SPLICE_PATTERNS = [
    # 日期：YYYY-MM-DD 后面紧跟多余数字，或日期串里出现两位月份/日期的合法范围外拼接
    (r"\d{4}-\d{2}-\d{2}\d+", "日期尾部残留数字（如 2026-11-091）"),
    (r"\d{4}-\d{2}-\d{2}-\d{2}", "日期出现三段以上（如 2026-11-09-01）"),
    # 中文日期：2026年11月9日9 / 2026年11月9日月
    # ★ 排除时间：日后面紧跟 "HH:MM"（如 2026年11月12日18:00）不算残留——
    #   实测误报一次（"2026年11月12日18:00前"），故用负向断言挡掉 "日" + 时刻
    (r"\d{4}年\d{1,2}月\d{1,2}日(?!\d{1,2}[:：])\d", "中文日期尾部残留数字"),
    (r"\d{4}年(\d{1,2}月){2,}", "中文日期月份重复（如 2026年3月11月）"),
    (r"\d{4}年\d{1,2}月\d{1,2}日[年月日]", "中文日期尾部残留单位"),
    # 同一句中"年月"紧邻重复
    (r"年(\s*)年", "「年年」重复"),
    (r"月(\s*)月", "「月月」重复"),
    (r"日(\s*)日", "「日日」重复"),
    # 金额：小数点后到 3 位以上（投标金额普遍两位小数）
    (r"\d[\d,]*\.\d{3,}(?![\d])", "金额小数位异常（≥3 位，多为替换残留）"),
    # 括号/书名号成对残留
    (r"》》", "书名号重复"),
    (r"））", "右括号重复"),
    (r"（（", "左括号重复"),
    # 占位符未清理的变体（全角空格框）
    (r"【[\s\u3000]*】", "空方括号占位残留"),
    (r"＿{2,}", "全角下划线残留"),
]


def check_splice(d, extra_patterns=None):
    """扫全文（含表格）找文本替换产生的拼接残留。

    只读、不改文件。返回 issues 列表。
    为什么需要：这类错误全部是「无异常报错、肉眼难发现、评委一眼看到」的类型，
    validate_doc 的 must/forbidden 关键词匹配抓不到，必须用模式扫描。
    """
    import re as _re
    issues = []
    patterns = list(SPLICE_PATTERNS) + list(extra_patterns or [])

    # 收集所有文本块（段落 + 表格单元格），记录出处便于定位
    blocks = []
    for pi, p in enumerate(d.paragraphs):
        if p.text.strip():
            blocks.append(("P%d" % pi, p.text))
    for ti, t in enumerate(d.tables):
        for ri, row in enumerate(t.rows):
            for ci, cell in enumerate(row.cells):
                if cell.text.strip():
                    blocks.append(("T%d[%d,%d]" % (ti, ri, ci), cell.text))

    hits = {}
    for where, text in blocks:
        for pat, desc in patterns:
            for m in _re.finditer(pat, text):
                # 允许白名单：某些国标号/证号本身含多段数字，人工确认即可
                frag = m.group(0)
                key = (desc, frag)
                if key not in hits:
                    hits[key] = {"desc": desc, "frag": frag, "locs": []}
                if len(hits[key]["locs"]) < 3:
                    ctx = text[max(0, m.start() - 12):m.end() + 12].replace("\n", " ")
                    hits[key]["locs"].append("%s …%s…" % (where, ctx))

    for (desc, frag), info in hits.items():
        issues.append({
            "rule": "G-拼接残留",
            "level": "严重",
            "msg": "%s → 命中「%s」，出现在 %s" % (desc, frag, "；".join(info["locs"])),
        })

    if not hits:
        issues.append({"rule": "G-拼接残留", "level": "信息",
                       "msg": "已扫 %d 个文本块 × %d 条模式，未发现拼接残留"
                              % (len(blocks), len(patterns))})
    return issues


# ---------- H. 登记表字段串人（复制模板后没逐字段改写） ----------
# 2026-11-12 某国企单位实测：从赵六的"资产评估师基本信息登记表"deepcopy 出李四、张三两张，
# 只改了姓名/年限/历史项目/填报日期 4 项，结果身份证号、出生年月、证号、邮箱、手机、
# 工作经历、擅长领域全是赵六的（4223XXXXXXXXXXXX75 / 44100013 / contact@example.com）。
# python-docx 不报错、zip 校验通过、能正常打开，**只有导 PDF 目检才看得见**。
# 判据：同一类登记表里，两个不同姓名"共用"同一个高辨识度身份字段 → 必是复制没改。
ID_LIKE = [
    ("身份证号", re.compile(r"^\d{17}[\dXx]$")),
    ("护照号", re.compile(r"^[EeGgDdSsPp]\d{8}$")),
    ("证书号", re.compile(r"^\d{8,20}$")),
]
EMAIL_RE = re.compile(r"^[\w.\-]+@[\w\-]+\.[\w.]+$")
MOBILE_RE = re.compile(r"^1[3-9]\d{9}$")


def _row_label(t, ri):
    """取某行最左侧的字段名（合并单元格会重复，取第一个非空短文本）"""
    for c in t.rows[ri].cells[:2]:
        txt = c.text.strip().replace("\n", "")
        if txt and len(txt) <= 12:
            return txt
    return ""


def check_form_fields(d, name_col=1):
    """H 项：同一批登记表里，不同姓名共用同一身份字段 = 复制模板未改写

    识别口径：表格首行首列是"姓名"，且行数 >= 8（登记表/简历表特征）；
    对每张表取"姓名"格的值 + 身份证/证书号/邮箱/手机等字段，
    按字段值分组，若同一字段值对应 >=2 个不同姓名 → 严重。
    """
    issues = []
    forms = []
    for ti, t in enumerate(d.tables):
        if len(t.rows) < 8 or len(t.columns) < 4:
            continue
        first = t.rows[0].cells[0].text.strip()
        if first != "姓名":
            continue
        # 取姓名
        name = t.rows[0].cells[name_col].text.strip().replace("\n", "")
        if not name or len(name) > 6:
            continue
        rec = {"table": ti, "name": name, "fields": {}}
        # 逐行扫字段（取第 1 列做字段名，第 2 列起做值）
        for ri in range(len(t.rows)):
            label = _row_label(t, ri)
            if not label:
                continue
            vals = []
            for c in t.rows[ri].cells[1:]:
                v = c.text.strip().replace("\n", "")
                if v:
                    vals.append(v)
            if not vals:
                continue
            v0 = vals[0]
            # 高辨识度字段才纳入比对
            for fname, pat in ID_LIKE:
                if pat.match(v0):
                    rec["fields"].setdefault(fname, set()).add(v0)
            if EMAIL_RE.match(v0):
                rec["fields"].setdefault("邮箱", set()).add(v0)
            if MOBILE_RE.match(v0):
                rec["fields"].setdefault("手机", set()).add(v0)
            if "出生年月" in label and re.search(r"\d{4}\s*年", v0):
                rec["fields"].setdefault("出生年月", set()).add(v0)
        if rec["fields"]:
            forms.append(rec)

    if len(forms) < 2:
        return [{"rule": "H-登记表字段", "level": "信息",
                 "msg": "识别到登记表 %d 张（需 >=2 张才能交叉比对）" % len(forms)}]

    # 按字段值分组，找"一值多人"
    shared = {}
    for rec in forms:
        for fname, vs in rec["fields"].items():
            for v in vs:
                shared.setdefault((fname, v), set()).add(rec["name"])

    bad = {k: v for k, v in shared.items() if len(v) >= 2}
    if bad:
        detail = []
        for (fname, v), names in list(bad.items())[:8]:
            detail.append("%s=%s 被 %s 共用" % (fname, v, "/".join(sorted(names))))
        issues.append({
            "rule": "H-登记表字段串人",
            "level": "严重",
            "msg": "不同人员共用同一身份字段（复制模板后未逐字段改写）—— 共 %d 处：%s"
                   % (len(bad), "；".join(detail)),
            "samples": [{"field": k[0], "value": k[1], "names": sorted(v)}
                        for k, v in list(bad.items())[:10]],
        })

    # 顺带报"字段数异常少"的表（可能漏填整块）
    thin = [r for r in forms if len(r["fields"]) < 2]
    if thin and len(forms) >= 3:
        issues.append({
            "rule": "H-登记表字段缺失",
            "level": "警告",
            "msg": "以下登记表高辨识度字段少于 2 项，可能整块未填：" +
                   "、".join("%s(T%d)" % (r["name"], r["table"]) for r in thin),
        })

    return [{"rule": "H-登记表", "level": "信息",
             "msg": "交叉比对 %d 张登记表（%s）"
                    % (len(forms), "、".join(r["name"] for r in forms))}] + issues


# ---------- I. 受控字段被擅自改写（2026-12 某土地项目教训） ----------
# 招标文件给出的"标的名称"必须原样照抄：不得加"（第N包）"后缀，不得换成项目名称。
# 这类错误 Word 不报错、zip 校验通过、肉眼扫一遍也看不出——只有对着招标文件原文核才发现。
_NAME_DUP_PATTERNS = [
    (r"项目项目", "项目名称重复"),
    (r"服务项目项目", "项目名称重复"),
    (r"评估服务评估服务", "名称重复"),
    (r"服务服务", "名称重复"),
]


def _uniq_cells(table):
    """按 tc 元素去重，绕开合并单元格导致 row.cells 重复计数。"""
    seen, out = set(), []
    for ri, row in enumerate(table.rows):
        for ci, cell in enumerate(row.cells):
            key = id(cell._tc)
            if key in seen:
                continue
            seen.add(key)
            out.append((ri, ci, cell))
    return out


def check_controlled_fields(d):
    """I. 受控字段擅自改写：名称重复词 / 标的名称加后缀 / 与项目名称混用。"""
    items = []

    # ---- I-1 名称重复词（跨 run 拆分会藏住，必须用段落全文检测）----
    def scan_dup(text, where):
        for pat, desc in _NAME_DUP_PATTERNS:
            if re.search(pat, text):
                items.append({
                    "level": "严重",
                    "msg": "受控字段名称重复词（%s @ %s）——疑似跨 run 拼接残留，"
                           "如「2026年度土地评估服务项目项目」" % (desc, where),
                    "sample": text.strip()[:90],
                })
                return

    for i, p in enumerate(d.paragraphs):
        scan_dup(p.text, "段落%d" % i)
    for ti, t in enumerate(d.tables):
        for ri, ci, cell in _uniq_cells(t):
            scan_dup(cell.text, "表%d行%d列%d" % (ti, ri, ci))

    # ---- I-2 标的名称列加括号后缀 / 疑似填成项目名称 ----
    for ti, t in enumerate(d.tables):
        if len(t.rows) < 2:
            continue
        hdr = [c.text.strip() for c in t.rows[0].cells]
        cols = [i for i, h in enumerate(hdr) if "标的名称" in h]
        if not cols:
            continue
        col = cols[0]
        vals = []
        for ri in range(1, len(t.rows)):
            cells = t.rows[ri].cells
            if col >= len(cells):
                continue
            v = cells[col].text.strip()
            # 跳过合计行（首列含"合计"）与空值/占位/大写行
            first = cells[0].text.strip() if cells else ""
            if "合计" in first or "总计" in first:
                continue
            if not v or v.startswith("大写") or v in ("/", "—", "-", "无"):
                continue
            vals.append(v)
            # 加括号后缀
            if re.search(r"[（(]\s*第?\s*\d+\s*包\s*[）)]", v):
                items.append({
                    "level": "警告",
                    "msg": "标的名称疑似擅自加包号后缀（表%d 第%d行）——"
                           "标的名称须原样照抄招标文件，包号由表头声明与序号列体现" % (ti, ri + 1),
                    "sample": v[:60],
                })
            # 疑似把项目名称填进标的名称栏
            elif len(v) > 8 and v.rstrip().endswith("项目"):
                items.append({
                    "level": "警告",
                    "msg": "标的名称疑似填成了项目名称（表%d 第%d行）——"
                           "请回招标文件投标邀请函查「标的名称」表格原文，"
                           "项目名称与标的名称是两个字段" % (ti, ri + 1),
                    "sample": v[:60],
                })
        # 同表内多行不一致
        if len(set(vals)) > 1:
            items.append({
                "level": "信息",
                "msg": "标的名称列存在 %d 种写法（表%d）——若非按包区分请统一"
                       % (len(set(vals)), ti),
                "sample": " ｜ ".join(sorted(set(vals)))[:110],
            })

    return items


# ---------- main ----------
def main():
    ap = argparse.ArgumentParser(description="投标文件改版后一致性核查（只读）")
    ap.add_argument("--doc", required=True, help="docx 路径")
    ap.add_argument("--pdf", default="", help="可选：同版 PDF，用于页码核查")
    ap.add_argument("--expect", action="append", default=[],
                    help="预期值，如 --expect 人数=11 --expect 服务人员=8（可多次）")
    ap.add_argument("--report", default="", help="输出 JSON 报告路径")
    ap.add_argument("--skip-images", action="store_true", help="跳过图片比例检查（较慢）")
    ap.add_argument("--extra-pattern", action="append", default=[],
                    help="补充拼接残留模式，格式 正则=说明（可多次），如 --extra-pattern '经开区|某旧项目='旧项目名残留'")
    ap.add_argument("--skip-splice", action="store_true", help="跳过 G 项拼接残留扫描")
    ap.add_argument("--skip-fields", action="store_true",
                    help="跳过 H 项登记表字段串人检查")
    ap.add_argument("--skip-controlled", action="store_true",
                    help="跳过 I 项受控字段擅自改写检查（标的名称加后缀/名称重复词）")
    args = ap.parse_args()

    expect = {}
    for kv in args.expect:
        if "=" in kv:
            k, v = kv.split("=", 1)
            try:
                expect[k.strip()] = int(v)
            except ValueError:
                pass

    d = docx.Document(args.doc)
    all_items = []

    issues, warns, totals = check_totals(d, expect.get("人数"))
    all_items += issues + warns
    all_items += check_numbering(d)
    all_items += check_absolute(d, expect.get("人数"))
    if not args.skip_images:
        all_items += check_image_ratio(args.doc)
    if args.pdf:
        all_items += check_pdf_pages(args.pdf)
    all_items += check_person_tables(d)
    if not args.skip_fields:
        all_items += check_form_fields(d)
    if not args.skip_controlled:
        all_items += check_controlled_fields(d)
    if not args.skip_splice:
        extra = []
        for kv in args.extra_pattern:
            if "=" in kv:
                pat, desc = kv.split("=", 1)
                extra.append((pat.strip(), desc.strip() or "自定义模式命中"))
        all_items += check_splice(d, extra)

    # 输出
    sev = {"严重": 0, "警告": 0, "信息": 0}
    for it in all_items:
        sev[it.get("level", "信息")] += 1

    print("=" * 74)
    print("一致性核查：%s" % args.doc)
    if args.pdf:
        print("同版 PDF  ：%s" % args.pdf)
    print("=" * 74)
    for it in all_items:
        lv = it.get("level", "信息")
        mark = {"严重": "[✗ 严重]", "警告": "[! 警告]", "信息": "[i 信息]"}.get(lv, "[?]")
        print("%s %s" % (mark, it.get("msg")))
        if it.get("sample"):
            print("        ＞ %s" % str(it["sample"])[:100])
    print("-" * 74)
    print("严重 %d ／ 警告 %d ／ 信息 %d" % (sev["严重"], sev["警告"], sev["信息"]))
    print("总人数口径分布：%s" % dict(sorted(totals.items())) if totals else "总人数口径分布：未识别")

    if args.report:
        with open(args.report, "w", encoding="utf-8") as f:
            json.dump({"doc": args.doc, "pdf": args.pdf,
                       "summary": sev, "items": all_items,
                       "totals": {str(k): len(v) for k, v in totals.items()}},
                      f, ensure_ascii=False, indent=2)
        print("报告已写入 %s" % args.report)

    sys.exit(2 if sev["严重"] else (1 if sev["警告"] else 0))


if __name__ == "__main__":
    main()
