#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
perf_inventory.py — 业绩素材库盘点与组合分析

用途：投标业绩整理的第一步。把散落在各目录/知识库/盖章台账里的业绩素材，
统一整理成结构化清单，回答三个问题：
  1) 我到底有哪些业绩？（全量清单，不靠记忆）
  2) 每项属于什么类型、什么证据形态？（能不能用）
  3) 按当前评分要求，选哪几项、还差什么？（组合决策）

用法：
  # 盘点目录（自动识别用地类型 + 证据形态）
  python perf_inventory.py scan --roots <dir1> <dir2> --out inventory.json

  # 从报告盖章台账补全（台账是最权威的全量报告清单）
  python perf_inventory.py from-ledger --xlsx <台账.xlsx> --out ledger.json

  # 按评分要求做组合测算
  python perf_inventory.py combine --inventory inventory.json \
      --need-type 3 --require-evidence qr_code --prefer-owner 某项目新区土地发展中心

  # 比对两个清单，找出台账有但素材库缺的（或反之）
  python perf_inventory.py diff --a ledger.json --b inventory.json

设计原则：
  - 只读扫描，不改任何源文件
  - 类型判定基于「文件名 + 备案页/封面文字（有文本层时）」，无文本层标注为 unknown 而非瞎猜
  - 证据形态分五级，直指能不能进标书
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime

# ---------------------------------------------------------------- 用地类型词表
# 顺序即优先级：先匹配到的算数（"住宅兼容商业"归住宅类，因为主体用途是住宅）
# 注意：判定前会先过 is_land_report() 闸门，非土地类报告一律 unknown，
# 避免"职业技术学院资产处置""轨道交通施工补偿"被误判成教育科研/交通用地。
LAND_USE_KEYWORDS = [
    ("住宅", ["城镇住宅用地", "住宅用地", "二类居住用地", "一类居住用地", "居住用地"]),
    ("商服", ["商业用地", "商服用地", "零售商业用地", "批发零售用地", "商务金融用地",
              "商业服务业用地", "住商混合用地", "商住用地"]),
    ("办公", ["办公用地"]),
    ("工业", ["工业用地", "一类工业用地", "二类工业用地", "三类工业用地", "工业兼容"]),
    ("教育科研", ["教育用地", "科研用地", "教育科研用地"]),
    ("供电", ["供电用地"]),
    ("公用设施", ["公用设施用地", "市政设施用地", "供热用地", "燃气用地"]),
    ("交通", ["交通用地", "铁路用地", "公路用地", "港口用地", "机场用地"]),
    ("仓储物流", ["仓储用地", "物流仓储用地", "仓储物流用地"]),
    ("公共管理", ["机关团体用地", "公共管理与公共服务用地", "公共管理用地"]),
    ("其他建设用地", ["国有建设用地", "国有出让土地使用权", "土地使用权正常市场价格"]),
]

# 土地类报告闸门词：命中任一才算土地估价报告
LAND_REPORT_GATE = [
    "土地使用权", "土地估价", "地价评估", "宗地", "出让地价",
    "收储土地", "土地市场价值", "土地价格", "划拨补办", "地价款",
    "土地使用权抵押", "土地使用权出让", "土地使用权转让",
]

# 干扰词：出现这些说明是「名字带土地/地价、实质不是土地估价报告」的房地产类报告
# 例：土地增值税、房地产市场租金、土地租金、房地产及土地市场租金
LAND_REPORT_NOISE = [
    "土地增值税", "房地产市场租金", "房地产及土地", "房产建筑物",
    "房地产市场价值", "房地产租金", "不动产", "房屋",
]

# 业务类型（本项目常见：收储 / 出让 / 抵押 / 征收 / 租金 / 司法）
BIZ_KEYWORDS = [
    ("收储", ["收储", "储备", "拟收储"]),
    ("出让", ["出让", "挂牌出让", "协议出让", "拍卖出让", "划拨补办出让", "补办出让"]),
    ("抵押", ["抵押"]),
    ("征收", ["征收", "拆迁", "占用土地补偿", "补偿"]),
    ("租金", ["租金", "出租", "租赁"]),
    ("司法", ["司法", "涉执", "法院", "拍卖"]),
    ("作价出资", ["作价出资", "作价返还", "作价入账", "公允价值"]),
    ("课税", ["课税", "土地增值税", "计税"]),
]

# 证据形态五级（从强到弱）
EVIDENCE_GRADES = [
    ("qr_code", "★最优：土地估价报告备案二维码页（可在线核验）"),
    ("contract", "☆可用：委托合同/业务约定书（含双方盖章、金额、服务内容）"),
    ("report_cover", "△勉强：仅有报告封面或正文，无备案页无合同"),
    ("ledger_only", "✗不可用：只有台账/清单记载，无实体文件"),
    ("unknown", "？待核：未打开或无法判读"),
]


# ---------------------------------------------------------------- 基础工具
def _norm(s: str) -> str:
    """归一化：去空白、全角转半角常见符号"""
    if not s:
        return ""
    s = s.replace("\u3000", " ")
    s = re.sub(r"\s+", "", s)
    return s


def is_land_report(text: str) -> bool:
    """闸门：判断是否为土地估价类报告。

    两层过滤：
      1) 命中 LAND_REPORT_GATE（土地使用权/宗地/地价…）
      2) 未命中 LAND_REPORT_NOISE（土地增值税/房地产市场租金/房屋…）
    目的在于剔除"名字里带土地、实质是房地产或税务报告"的干扰项——
    这类报告不能作为土地评估业绩，混进来会虚增业绩池。
    """
    t = _norm(text)
    if not t:
        return False
    if any(_norm(n) in t for n in LAND_REPORT_NOISE):
        return False
    return any(_norm(g) in t for g in LAND_REPORT_GATE)


def classify_land_use(text: str) -> str:
    """按关键词判定用地类型，返回中文类型名或 unknown。
    先过土地类闸门，非土地报告直接 unknown。"""
    t = _norm(text)
    if not t or not is_land_report(t):
        return "unknown"
    for label, kws in LAND_USE_KEYWORDS:
        for kw in kws:
            if _norm(kw) in t:
                return label
    return "unknown"


def classify_biz(text: str) -> str:
    t = _norm(text)
    if not t:
        return "unknown"
    hits = []
    for label, kws in BIZ_KEYWORDS:
        for kw in kws:
            if _norm(kw) in t:
                hits.append(label)
                break
    return "/".join(hits) if hits else "unknown"


def extract_report_no(text: str) -> str:
    """从文本/文件名中抽取报告编号（兼容 2024-TJ-40004 / 2024-4-0030 等）"""
    t = text or ""
    pats = [
        (r"(?:TJ|tj)[-_]?(\d{3,5})", lambda m: f"TJ-{m.group(1)}"),
        (r"(\d{4})-([A-Z]{1,3})-(\d{4,5})", lambda m: f"{m.group(1)}-{m.group(2)}-{m.group(3)}"),
        (r"(\d{4})-(\d)-(\d{4,5})", lambda m: f"{m.group(1)}-{m.group(2)}-{m.group(3)}"),
        (r"(\d{4})-([A-Z]\d*)-(\d{3,5})", lambda m: f"{m.group(1)}-{m.group(2)}-{m.group(3)}"),
    ]
    for p, fmt in pats:
        m = re.search(p, t)
        if m:
            return fmt(m)
    return ""


def extract_date(text: str) -> str:
    """抽取日期，统一成 YYYY-MM-DD"""
    t = text or ""
    m = re.search(r"(20\d{2})\s*[-年./]\s*(\d{1,2})\s*[-月./]\s*(\d{1,2})", t)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.search(r"(20\d{2})\s*[-年./]\s*(\d{1,2})", t)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-00"
    return ""


def extract_fields_from_text(text: str) -> dict:
    """从备案页/报告封面正文中抽取结构化字段。

    备案页（土地估价报告备案系统打印件）标准版式：
        备案号：4418124BA0133
        查询码：6A630FB0
        土地估价报告
        项目名称：<委托方全称>拟<业务>所涉及的位于<坐落>的一宗<用地类型>土地使用权...评估
        受托估价单位：某某资产评估土地房地产估价有限公司
        土地估价报告编号：（某某）（2024）（估）字第TJ-40001号
        提交估价报告日期：2024年6月14日
        估价报告备案日期：2024年6月19日
    """
    t = text or ""
    flat = _norm(t)
    out = {}

    m = re.search(r"备案号[:：]\s*([0-9A-Z]{8,})", flat)
    if m:
        out["beian_no"] = m.group(1)
    m = re.search(r"查询码[:：]?\s*([0-9A-Z]{6,})", flat)
    if m:
        out["query_code"] = m.group(1)

    m = re.search(r"项\s*目\s*名\s*称[:：](.+?)(?:受托估价单位|土地估价报告编号|$)", flat)
    if m:
        out["project"] = m.group(1)

    m = re.search(r"土地估价报告编号[:：]?\s*(.+?)(?:提交估价报告日期|估价报告备案日期|$)", flat)
    if m:
        out["report_no"] = m.group(1)

    # 提交日 与 备案日 分别抽
    m = re.search(r"提交估价报告日期[:：]?\s*(20\d{2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})", flat)
    if m:
        out["submit_date"] = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.search(r"备案日期[:：]?\s*(20\d{2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})", flat)
    if m:
        out["beian_date"] = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"

    # 委托方：项目名称里"...拟"之前的部分
    proj = out.get("project", "")
    m = re.match(r"(.+?)拟", proj)
    if m:
        out["client"] = m.group(1)

    return out


# ---------------------------------------------------------------- PDF 探测
def probe_pdf(path: str, max_pages: int = 3) -> dict:
    """探测 PDF：页数、有无文本层、首页文字、是否含备案号/查询码、结构化字段"""
    info = {
        "pages": 0,
        "has_text_layer": False,
        "head_text": "",
        "has_beian": False,     # 备案号
        "has_query_code": False,  # 查询码
        "fields": {},
    }
    try:
        import pymupdf
    except ImportError:
        info["error"] = "pymupdf 未安装"
        return info
    try:
        doc = pymupdf.open(path)
        info["pages"] = len(doc)
        buf = []
        for i in range(min(max_pages, len(doc))):
            buf.append(doc[i].get_text() or "")
        txt = "\n".join(buf)
        doc.close()
        info["head_text"] = _norm(txt)[:600]
        info["has_text_layer"] = bool(info["head_text"].strip())
        joined = _norm(txt)
        info["has_beian"] = bool(re.search(r"备案号[:：]?\d{10,}", joined))
        info["has_query_code"] = "查询码" in joined
        if info["has_text_layer"]:
            info["fields"] = extract_fields_from_text(txt)
    except Exception as e:  # noqa: BLE001
        info["error"] = str(e)[:120]
    return info


def grade_evidence(path: str, info: dict) -> str:
    """按实体文件判定证据形态"""
    low = path.lower()
    if info.get("has_beian") and info.get("has_query_code"):
        return "qr_code"
    if "备案页" in path or "备案回执" in path:
        return "qr_code"
    if "合同" in path or "约定书" in path:
        return "contract"
    if low.endswith(".pdf"):
        return "report_cover" if info.get("has_text_layer") else "unknown"
    if low.endswith((".docx", ".doc")):
        return "ledger_only"
    if low.endswith((".xlsx", ".json", ".md")):
        return "ledger_only"
    return "unknown"


# ---------------------------------------------------------------- scan
def cmd_scan(args) -> int:
    """扫描目录，产出结构化业绩素材清单"""
    files = []
    for root in args.roots:
        root = os.path.abspath(root)
        if not os.path.isdir(root):
            print(f"[WARN] 不是目录，跳过：{root}", file=sys.stderr)
            continue
        cap = args.max_per_root or 10 ** 9
        n = 0
        for dp, _dn, fn in os.walk(root):
            if n >= cap:
                break
            for f in fn:
                if f.startswith("~$") or f.startswith("."):
                    continue
                ext = os.path.splitext(f)[1].lower()
                if ext not in (".pdf", ".docx", ".doc", ".xlsx", ".json"):
                    continue
                files.append(os.path.join(dp, f))
                n += 1

    print(f"共发现候选文件 {len(files)} 个，开始探测……", file=sys.stderr)

    items = []
    for idx, fp in enumerate(files, 1):
        name = os.path.basename(fp)
        rec = {
            "file": fp,
            "name": name,
            "dir": os.path.dirname(fp),
            "ext": os.path.splitext(name)[1].lower(),
            "report_no": extract_report_no(name),
            "land_use": classify_land_use(name),
            "biz_type": classify_biz(name),
            "date": extract_date(name),
            "evidence": "unknown",
            "pages": 0,
        }
        if rec["ext"] == ".pdf":
            if idx % 50 == 0:
                print(f"  ...已处理 {idx}/{len(files)}", file=sys.stderr)
            info = probe_pdf(fp, max_pages=args.probe_pages)
            rec["pages"] = info.get("pages", 0)
            rec["has_text_layer"] = info.get("has_text_layer", False)
            fld = info.get("fields") or {}

            # 正文抽取的字段优先于文件名（正文更权威）
            if fld.get("beian_no"):
                rec["beian_no"] = fld["beian_no"]
            if fld.get("query_code"):
                rec["query_code"] = fld["query_code"]
            if fld.get("client"):
                rec["client"] = fld["client"]
            if fld.get("project"):
                rec["project"] = fld["project"]
            if fld.get("report_no"):
                rec["report_no"] = fld["report_no"]
            rec["submit_date"] = fld.get("submit_date", "")
            rec["beian_date"] = fld.get("beian_date", "")
            if fld.get("beian_date"):
                rec["date"] = fld["beian_date"]
            elif fld.get("submit_date"):
                rec["date"] = fld["submit_date"]

            # 无正文时回落到文件名/首页文字判型
            probe_text = fld.get("project") or fld.get("client") or info.get("head_text", "")
            if rec["land_use"] == "unknown" and probe_text:
                rec["land_use"] = classify_land_use(probe_text)
            if rec["biz_type"] == "unknown" and probe_text:
                rec["biz_type"] = classify_biz(probe_text)
            if not rec["report_no"]:
                rec["report_no"] = extract_report_no(info.get("head_text", ""))
            rec["evidence"] = grade_evidence(fp, info)
            if info.get("error"):
                rec["probe_error"] = info["error"]
        else:
            rec["evidence"] = grade_evidence(fp, {})
        items.append(rec)

    out = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "roots": [os.path.abspath(r) for r in args.roots],
        "total": len(items),
        "items": items,
    }
    out_path = args.out or "perf_inventory.json"
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)

    _print_summary(items)
    print(f"\n清单已写入：{out_path}")
    return 0


def _print_summary(items):
    print("\n" + "=" * 66)
    print("用地类型分布")
    for k, v in Counter(i["land_use"] for i in items).most_common():
        print(f"  {k:10s} {v:4d}")
    print("\n业务类型分布")
    for k, v in Counter(i["biz_type"] for i in items).most_common():
        print(f"  {k:10s} {v:4d}")
    print("\n证据形态分布")
    grade_name = dict(EVIDENCE_GRADES)
    for k, v in Counter(i["evidence"] for i in items).most_common():
        print(f"  {k:14s} {v:4d}   {grade_name.get(k, '')}")
    print("=" * 66)


# ---------------------------------------------------------------- from-ledger
LEDGER_COLS = {
    "report_no": ["报告编号", "报告文号", "编号"],
    "client": ["委托方", "客户名称", "委托单位"],
    "project": ["报告名称", "项目名称", "项目内容"],
    "date": ["盖章时间", "报告日期", "出具日期", "申请时间"],
    "signers": ["签字评估师", "估价师"],
}


def cmd_from_ledger(args) -> int:
    """从报告盖章台账（Excel）提取全量报告清单"""
    try:
        import openpyxl
    except ImportError:
        print("[FAIL] 需要 openpyxl", file=sys.stderr)
        return 2
    wb = openpyxl.load_workbook(args.xlsx, data_only=True, read_only=True)
    ws = wb[args.sheet] if args.sheet else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # 定位表头行（含"报告编号"的行）
    hdr_i, col_map = None, {}
    for i, row in enumerate(rows[:20]):
        cells = [str(c or "").strip() for c in row]
        if any("报告编号" in c for c in cells):
            hdr_i = i
            for key, aliases in LEDGER_COLS.items():
                for a in aliases:
                    if a in cells:
                        col_map[key] = cells.index(a)
                        break
            break
    if hdr_i is None:
        print("[FAIL] 未找到表头（需含'报告编号'）", file=sys.stderr)
        return 2
    print(f"表头在第 {hdr_i+1} 行，识别列：{col_map}", file=sys.stderr)

    items = []
    for row in rows[hdr_i + 1:]:
        if not row:
            continue
        get = lambda k: (row[col_map[k]] if k in col_map and col_map[k] < len(row) else None)  # noqa: E731
        rno = str(get("report_no") or "").strip()
        proj = str(get("project") or "").strip()
        if not rno and not proj:
            continue
        items.append({
            "report_no": rno,
            "client": str(get("client") or "").strip(),
            "project": proj,
            "date": extract_date(str(get("date") or "")),
            "raw_date": str(get("date") or "").strip(),
            "signers": str(get("signers") or "").strip(),
            "land_use": classify_land_use(proj),
            "biz_type": classify_biz(proj),
        })

    out = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "source": os.path.abspath(args.xlsx),
        "total": len(items),
        "items": items,
    }
    out_path = args.out or "ledger.json"
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    print(f"\n台账 {len(items)} 条已写入：{out_path}")
    print("\n用地类型分布：")
    for k, v in Counter(i["land_use"] for i in items).most_common():
        print(f"  {k:10s} {v:4d}")
    return 0


# ---------------------------------------------------------------- combine
def cmd_combine(args) -> int:
    """按评分要求做业绩组合测算"""
    with open(args.inventory, encoding="utf-8") as f:
        data = json.load(f)
    items = data.get("items", [])
    if not items:
        print("[FAIL] 清单为空", file=sys.stderr)
        return 2

    # 只保留达到证据门槛的
    min_grades = {"qr_code": {"qr_code"},
                  "contract": {"qr_code", "contract"},
                  "any": {"qr_code", "contract", "report_cover", "unknown"}}
    allow = min_grades[args.require_evidence]
    usable = [i for i in items if i.get("evidence") in allow]

    # 排除实体（同名不同人、作废、被否决的）
    if args.exclude:
        kws = [k.strip() for k in args.exclude.split(",") if k.strip()]
        before = len(usable)
        usable = [i for i in usable
                  if not any(k in (i.get("name", "") + i.get("project", "") + i.get("client", ""))
                             for k in kws)]
        print(f"排除实体 {kws}：{before} → {len(usable)}")

    # 同业主优先排序
    if args.prefer_owner:
        key = _norm(args.prefer_owner)
        usable.sort(key=lambda i: (0 if key in _norm(i.get("client", "") + i.get("project", "")) else 1,
                                   i.get("date") or ""))

    # 每个「备案号 > 委托方+报告编号 > 文件名」去重，保留证据最强的
    grade_rank = {g: n for n, (g, _) in enumerate(EVIDENCE_GRADES)}

    def dedup_key(i):
        if i.get("beian_no"):
            return ("beian", i["beian_no"])
        if i.get("client") or i.get("report_no"):
            return ("cr", i.get("client", ""), i.get("report_no", ""))
        return ("name", i.get("name", ""))

    best = {}
    for i in usable:
        k = dedup_key(i)
        cur = best.get(k)
        if cur is None or grade_rank.get(i["evidence"], 99) < grade_rank.get(cur["evidence"], 99):
            best[k] = i
    pool = list(best.values())
    print(f"去重后可用业绩 {len(pool)} 项（证据门槛：{args.require_evidence}）")

    # 按类型覆盖挑选
    need = args.need_type
    picked, by_type = [], defaultdict(list)
    for i in pool:
        by_type[i["land_use"]].append(i)
    # 先每类型取一项（优先同业主、证据强）
    for t, lst in sorted(by_type.items(), key=lambda kv: -len(kv[1])):
        if len(picked) >= need:
            break
        lst.sort(key=lambda i: grade_rank.get(i["evidence"], 99))
        picked.append(lst[0])

    # 不足则按证据强度补齐
    rest = [i for i in pool if i not in picked]
    rest.sort(key=lambda i: grade_rank.get(i["evidence"], 99))
    while len(picked) < need and rest:
        picked.append(rest.pop(0))

    print("\n" + "=" * 70)
    print(f"推荐组合（{len(picked)}/{need} 项）")
    print("=" * 70)
    for n, i in enumerate(picked, 1):
        print(f"{n}. [{i['land_use']}/{i['biz_type']}] {i.get('name', '')[:60]}")
        print(f"   委托方：{i.get('client', '-')}  编号：{i.get('report_no', '-')}  "
              f"日期：{i.get('date', '-')}  证据：{i['evidence']}")
    types = {i["land_use"] for i in picked}
    print(f"\n覆盖用地类型：{len(types)} 种 → {sorted(types)}")
    if len(types) < args.need_type:
        print(f"⚠ 类型不足：需要 {args.need_type} 种，当前 {len(types)} 种")
        print(f"  可用类型池：{dict((k, len(v)) for k, v in sorted(by_type.items()))}")
    uncovered = set(by_type) - types
    if uncovered:
        print(f"  未入选的类型：{sorted(uncovered)}")
    print("=" * 70)
    return 0


# ---------------------------------------------------------------- diff
def cmd_diff(args) -> int:
    """比对两个清单，找出只在一边出现的"""
    def load(p):
        with open(p, encoding="utf-8") as f:
            return json.load(f).get("items", [])

    def key(i):
        return (i.get("report_no") or "").strip() or _norm(i.get("name", ""))[:40]

    a, b = load(args.a), load(args.b)
    ka = {key(i) for i in a if key(i)}
    kb = {key(i) for i in b if key(i)}

    only_a = [i for i in a if key(i) and key(i) not in kb]
    only_b = [i for i in b if key(i) and key(i) not in ka]
    print(f"A（{args.a}）{len(a)} 条，B（{args.b}）{len(b)} 条")
    print(f"\n仅在 A 出现 {len(only_a)} 条（B 缺失，需补素材）：")
    for i in only_a[: args.limit]:
        print(f"  {i.get('report_no', '-'):20s} {i.get('name', i.get('project', ''))[:60]}")
    print(f"\n仅在 B 出现 {len(only_b)} 条（A 未登记）：")
    for i in only_b[: args.limit]:
        print(f"  {i.get('report_no', '-'):20s} {i.get('name', i.get('project', ''))[:60]}")
    return 0


# ---------------------------------------------------------------- main
def main(argv=None):
    ap = argparse.ArgumentParser(description="业绩素材库盘点与组合分析")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("scan", help="扫描目录产出结构化清单")
    p.add_argument("--roots", nargs="+", required=True)
    p.add_argument("--out", default="perf_inventory.json")
    p.add_argument("--probe-pages", type=int, default=3, help="每份 PDF 探测前 N 页文字")
    p.add_argument("--max-per-root", type=int, default=0, help="每个根目录最多扫多少文件（0=不限）")
    p.set_defaults(func=cmd_scan)

    p = sub.add_parser("from-ledger", help="从报告盖章台账提取")
    p.add_argument("--xlsx", required=True)
    p.add_argument("--sheet", default="")
    p.add_argument("--out", default="ledger.json")
    p.set_defaults(func=cmd_from_ledger)

    p = sub.add_parser("combine", help="按评分要求做组合测算")
    p.add_argument("--inventory", required=True)
    p.add_argument("--need-type", type=int, default=3, help="需要覆盖几种用地类型")
    p.add_argument("--require-evidence", default="contract",
                   choices=["qr_code", "contract", "any"])
    p.add_argument("--prefer-owner", default="", help="优先的委托方关键词（同业主优先）")
    p.add_argument("--exclude", default="", help="排除关键词，逗号分隔")
    p.set_defaults(func=cmd_combine)

    p = sub.add_parser("diff", help="比对两个清单")
    p.add_argument("--a", required=True)
    p.add_argument("--b", required=True)
    p.add_argument("--limit", type=int, default=30)
    p.set_defaults(func=cmd_diff)

    args = ap.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
