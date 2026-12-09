#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
personnel_pool.py — 人员"三证交叉池"测算

场景：评分表按证书类别分档（如 房地产估价师≥10人得5分 / 土地估价师≥7人得5分 /
资产评估师≥5人得3分），需要先回答"我到底有多少人可报、够不够满档"。

做法：把各类证书名册 docx 的姓名、社保证件目录的姓名，两两求交集，
得到「某几类证书齐全 ∩ 有社保」的人员池，再按门槛判定是否够数。

为什么必须交叉：证书名册能证明"持证"，社保册能证明"在本单位在缴"，
两者都满足才能进评分材料（条款常写"提供证书及社保复印件"）。
只管证书数量会虚高，只管社保会漏掉持证人。

用法：
  python personnel_pool.py \
    --cert "房地产估价师=D:/.../002-02-01房地产估价师证书.docx" \
    --cert "土地估价师=D:/.../002-03-01土地估价师证书.docx" \
    --cert "资产评估师=D:/.../002-01-01资产评估师登记卡.docx" \
    --social-dir "D:/.../评估师JPG" \
    --need "房地产估价师=10" --need "土地估价师=7" --need "资产评估师=5" \
    --out pool.json

姓名来源支持：
  .docx  取正文短段落（1<长度<=6 且为中文姓名形态），跳过首段标题
  .txt/.csv  每行一个姓名

输出：
  每类证书人数、各类交集池、三证/双证齐全名单、按门槛的满足判定与余量
"""
import argparse
import json
import os
import re
import sys

CN_NAME = re.compile(r"^[\u4e00-\u9fa5·]{2,6}$")
# 名册里常见的非姓名短段落（表头/说明/占位）
NOISE = {
    "序号", "姓名", "合计", "备注", "说明", "合计人数", "小计",
}


def _clean(name: str) -> str:
    name = (name or "").strip()
    name = re.sub(r"\s+", "", name)
    name = re.sub(r"[（(]\d+[)）]$", "", name)   # 去掉文件名里的 (1)/(2)
    name = name.replace("0000", "")
    return name


def names_from_docx(path: str):
    """从 docx 取姓名：正文短段落，跳过首段（通常是标题）。"""
    try:
        import docx
    except ImportError:
        raise SystemExit("需要 python-docx：pip install python-docx")
    d = docx.Document(path)
    out, seen = [], set()
    paras = [p.text.strip() for p in d.paragraphs]
    # 跳过首个非空段（标题，如"注册房地产估价师汇总表（69人）"）
    first_skipped = False
    for t in paras:
        if not t:
            continue
        if not first_skipped:
            first_skipped = True
            if not CN_NAME.match(t):      # 首段不是姓名就跳过
                continue
        t = _clean(t)
        if t in NOISE or not CN_NAME.match(t):
            continue
        if t not in seen:
            seen.add(t)
            out.append(t)
    return out


def names_from_text(path: str):
    out, seen = [], set()
    with open(path, encoding="utf-8-sig", errors="ignore") as f:
        for line in f:
            t = _clean(line.split(",")[0])
            if t and t not in NOISE and CN_NAME.match(t) and t not in seen:
                seen.add(t)
                out.append(t)
    return out


def load_names(path: str):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return names_from_docx(path)
    return names_from_text(path)


def names_from_dir(path: str):
    """从社保证件目录取姓名：文件名去扩展名、去 0000 与 (1) 后缀。"""
    if not os.path.isdir(path):
        raise SystemExit("社保证件目录不存在：%s" % path)
    out, seen = [], set()
    for fn in sorted(os.listdir(path)):
        if fn.startswith("~$"):
            continue
        stem = os.path.splitext(fn)[0]
        t = _clean(stem)
        if t and CN_NAME.match(t) and t not in seen:
            seen.add(t)
            out.append(t)
    return out


def parse_kv(items, sep="="):
    """['房地产估价师=10', ...] -> [('房地产估价师','10'), ...]"""
    res = []
    for it in items or []:
        if sep in it:
            k, v = it.split(sep, 1)
            res.append((k.strip(), v.strip()))
        else:
            res.append((it.strip(), ""))
    return res


def declared_count(path: str):
    """从名册文件名里读"共N人"（也兼容"共71，"、"（71人）"），用于校验实际抽出人数。
    实测有位图版名册含残留姓名段（文件写71人，正文抽出74人），
    不对齐就说明有噪声段落或漏抽，必须人工看一眼。"""
    base = os.path.basename(path)
    m = re.search(r"共\s*(\d{1,4})", base)
    if not m:
        m = re.search(r"[（(]\s*(\d{1,4})\s*[人名]", base)
    return int(m.group(1)) if m else None


def main():
    ap = argparse.ArgumentParser(description="人员三证交叉池测算")
    ap.add_argument("--cert", action="append", default=[],
                    help="证书类别=名册文件(.docx/.txt/.csv)，可重复")
    ap.add_argument("--social-dir", default="", help="社保证件目录（文件名即姓名）")
    ap.add_argument("--social-names", default="", help="或直接给姓名，逗号分隔")
    ap.add_argument("--need", action="append", default=[],
                    help="门槛：证书类别=人数，可重复")
    ap.add_argument("--out", default="", help="结果 JSON 输出路径")
    args = ap.parse_args()

    certs = {}
    count_check = []
    for cat, path in parse_kv(args.cert):
        if not os.path.exists(path):
            raise SystemExit("名册文件不存在：%s" % path)
        certs[cat] = load_names(path)
        dec = declared_count(path)
        if dec is not None and dec != len(certs[cat]):
            count_check.append({
                "类别": cat,
                "文件名标注": dec,
                "实际抽出": len(certs[cat]),
                "差值": len(certs[cat]) - dec,
                "提示": "不一致：可能有噪声段落（已删除人员的姓名残留）或漏抽，须人工核对名单",
            })

    if args.social_dir:
        social = names_from_dir(args.social_dir)
        social_src = args.social_dir
    elif args.social_names:
        social = [_clean(x) for x in args.social_names.split(",") if _clean(x)]
        social_src = "(inline)"
    else:
        social = []
        social_src = "(未提供)"
    sset = set(social)

    report = {
        "证书类别": {k: {"人数": len(v), "名单": v} for k, v in certs.items()},
        "社保册": {"来源": social_src, "人数": len(social), "名单": social},
        "交集": {},
        "门槛判定": [],
        "名单人数校验": count_check,
        "建议": [],
    }

    # 单类 ∩ 社保
    for cat, lst in certs.items():
        inter = [n for n in lst if n in sset] if sset else list(lst)
        report["交集"][cat] = {"人数": len(inter), "名单": inter}

    # 多类全交集（按证书数量从多到少列组合）
    cats = list(certs.keys())
    from itertools import combinations
    if len(cats) >= 2:
        combos = []
        for r in range(len(cats), 1, -1):
            for combo in combinations(cats, r):
                sets = [set(certs[c]) for c in combo]
                common = set.intersection(*sets)
                if sset:
                    common &= sset
                if common:
                    combos.append({
                        "组合": " + ".join(combo),
                        "人数": len(common),
                        "名单": sorted(common),
                    })
        report["组合交集"] = combos

    # 门槛判定
    for cat, need_s in parse_kv(args.need):
        try:
            need = int(need_s)
        except ValueError:
            continue
        have = report["交集"].get(cat, {}).get("人数", 0)
        if cat not in certs:
            report["门槛判定"].append({
                "类别": cat, "需求": need, "现有": 0,
                "结论": "未提供该类证书名册", "余量": -need,
            })
            continue
        ok = have >= need
        report["门槛判定"].append({
            "类别": cat, "需求": need, "现有": have,
            "结论": "满足" if ok else "不足",
            "余量": have - need,
        })

    # 建议：能否用同一批人同时满足多档
    if len(cats) >= 2 and "组合交集" in report:
        top = report["组合交集"][0]
        report["建议"].append(
            "最大公共池「%s」共 %d 人；若该数 ≥ 各档门槛最大值，则一支队伍即可同时满足全部档位"
            % (top["组合"], top["人数"])
        )
    short = [x for x in report["门槛判定"] if x["结论"] != "满足"]
    if short:
        report["建议"].append(
            "未达标：%s" % "；".join("%s 需%d有%d" % (x["类别"], x["需求"], x["现有"]) for x in short)
        )
    else:
        report["建议"].append("所有门槛均已满足。")

    # 打印
    print("=" * 60)
    print("人员三证交叉池测算")
    print("=" * 60)
    for cat, info in report["证书类别"].items():
        print("  %-12s 持证 %3d 人" % (cat, info["人数"]))
    print("  %-12s 社保册 %3d 人（%s）" % ("", len(social), social_src))
    if count_check:
        print("-" * 60)
        for c in count_check:
            print("  !! %-12s 文件名标注 %d，实际抽出 %d（差 %+d）→ 人工核对名单"
                  % (c["类别"], c["文件名标注"], c["实际抽出"], c["差值"]))
    print("-" * 60)
    for cat, info in report["交集"].items():
        print("  %-12s 证书+社保 %3d 人" % (cat, info["人数"]))
    if "组合交集" in report:
        print("-" * 60)
        for c in report["组合交集"][:5]:
            print("  [%s] %d 人：%s" % (c["组合"], c["人数"], "、".join(c["名单"])))
    print("-" * 60)
    for x in report["门槛判定"]:
        flag = "OK " if x["结论"] == "满足" else "!! "
        print("  %s%-12s 需%2d / 现有%3d / 余量%+d / %s"
              % (flag, x["类别"], x["需求"], x["现有"], x["余量"], x["结论"]))
    print("-" * 60)
    for s in report["建议"]:
        print("  · " + s)

    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
        print("\n结果已写入：%s" % args.out)

    print("\nREPORT_JSON " + json.dumps(
        {"ok": True, "cert_counts": {k: len(v) for k, v in certs.items()},
         "pool_counts": {k: v["人数"] for k, v in report["交集"].items()},
         "judgement": report["门槛判定"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
