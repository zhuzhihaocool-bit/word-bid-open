# -*- coding: utf-8 -*-
"""
reuse_template.py — 历史标书模板改版复用（clone-and-rename）

场景：同一分标 / 同一采购人的往期成品（投标文件、支撑材料、承诺函合集等）
需要"另存为本项目版本"。这是招投标最高频的场景之一，手工改易漏。

本脚本做三件事：
  1. --scan    dump 段落级可见文本 + 标出全部敏感词位置，供人工判断
              哪些必须改、哪些是评分标准/法规原文引用必须保留
  2. --rules   按 rules.json 逐条调 officecli 全局 find/replace
              （强制 OFFICECLI_NO_AUTO_RESIDENT=1：沙箱中常驻进程跨调用不落盘）
  3. 验证      回读 must/forbidden 计数 + 图片/表格/blip 数与源文件比对

用法:
  # 第一步：扫描（必做，人工过一遍敏感词清单）
  python reuse_template.py --doc 新版.docx --source 源版.docx --scan

  # 第二步：按规则替换并验证
  python reuse_template.py --doc 新版.docx --source 源版.docx --rules rules.json

rules.json 格式:
  {
    "replacements": [
      {"label": "项目名称", "find": "…第四次工程及服务公开招标采购",
       "replace": "…新增第一次服务公开谈判采购", "expect": 1},
      {"label": "落款日期", "find": "7__月__20__日", "replace": "10__月__19__日", "expect": 2}
    ],
    "must_after":      [{"label": "新项目名", "text": "新增第一次服务公开谈判采购"}],
    "forbidden_after": [{"label": "旧项目名", "text": "第四次工程及服务"},
                        {"label": "旧编号",   "text": "XXXXXX"}]
  }

  expect: 期望匹配处数；省略或 -1 表示不校验（跨 run 拆分时 raw 计数会失真，
          以 officecli 返回的 matched 为准）

退出码: 0=全部通过；1=有 SKIP（find 未命中，通常已改过）；2=有 FAIL
"""
import zipfile, re, json, sys, os, subprocess, shutil, argparse
from html import unescape

# 敏感词扫描库：按"必须人工判断"分类，不做自动替换
SCAN_PATTERNS = [
    ("批次序号",   r"第[一二三四五六七八九十]+次"),
    ("采购方式",   r"公开招标|公开谈判|竞争性谈判|竞争性磋商|询价|比选|框架协议"),
    ("项目编号",   r"\b\d{6}\b|\b[A-Z]{2}\d{6}[A-Z0-9]*\b"),
    ("主体称谓",   r"投标人|供应商|响应供应商|报价人|应答人|投标方"),
    ("活动用语",   r"投标截止日|开标|评标|中标|投标活动|响应活动"),
    ("落款日期",   r"20\d{2}\s*年\s*\d{1,2}\s*月|20\d{2}\s*[-/]\s*\d{1,2}"),
    ("盖章表述",   r"投标专用章|响应专用章|公章|单位公章"),
    ("地域单位",   r"天津|深圳|北京|上海|河北|山东|广东"),
]


def find_officecli():
    for cand in (shutil.which("officecli"),
                 r"C:/Users/%s/AppData/Local/OfficeCLI/officecli" % os.environ.get("USERNAME", ""),
                 os.path.expanduser("~/AppData/Local/OfficeCLI/officecli.exe"),
                 os.path.expanduser("~/.local/bin/officecli")):
        if cand and os.path.isfile(cand):
            return cand
    return None


def read_xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8", "ignore")


def para_texts(xml):
    """返回 [(para_index, 可见文本)]；可见文本按段落拼 <w:t>，跨 run 自动合并"""
    out = []
    for i, pel in enumerate(re.findall(r"<w:p[ >/].*?</w:p>|<w:p/>", xml, re.S)):
        t = unescape("".join(re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", pel, re.S)))
        if t.strip():
            out.append((i, t))
    return out


def stats(path):
    xml = read_xml(path)
    with zipfile.ZipFile(path) as z:
        media = len([n for n in z.namelist() if n.startswith("word/media/")])
    return {
        "media": media,
        "blip": len(re.findall(r"<a:blip\b", xml)),
        "tables": len(re.findall(r"<w:tbl>", xml)),
        "paras": len(re.findall(r"<w:p[ >/]", xml)),
    }


def do_scan(doc, source=None):
    xml = read_xml(doc)
    paras = para_texts(xml)
    print("=== 敏感词扫描（人工判断哪些必须改 / 哪些是原文引用须保留）===")
    print("文档: %s（含文字段落 %d）" % (os.path.abspath(doc), len(paras)))
    total = 0
    for label, pat in SCAN_PATTERNS:
        hits = []
        for idx, t in paras:
            for m in re.finditer(pat, t):
                s, e = max(0, m.start() - 22), min(len(t), m.end() + 22)
                hits.append((idx, m.group(0), t[s:e]))
        if hits:
            print("\n## %s（%d 处）" % (label, len(hits)))
            for idx, word, ctx in hits[:12]:
                print("  [p%d] «%s» …%s…" % (idx, word, ctx.replace("\n", " ")))
            if len(hits) > 12:
                print("  … 其余 %d 处省略" % (len(hits) - 12))
            total += len(hits)
    print("\n--- 合计敏感点 %d 处。注意：评分标准/法规原文中的'投标人''投标截止日'属引用，不应改。" % total)

    if source and os.path.isfile(source):
        s0, s1 = stats(source), stats(doc)
        print("\n=== 与源文件结构比对 ===")
        print("  源: media=%(media)d blip=%(blip)d 表格=%(tables)d 段落=%(paras)d" % s0)
        print("  新: media=%(media)d blip=%(blip)d 表格=%(tables)d 段落=%(paras)d" % s1)
        diff = [k for k in ("media", "blip", "tables") if s0[k] != s1[k]]
        print("  %s" % ("⚠ 差异项: " + ", ".join(diff) if diff else "✓ media/blip/表格一致（内容无损）"))
    return 0


def run_replace(doc, item, officecli):
    env = dict(os.environ)
    env["OFFICECLI_NO_AUTO_RESIDENT"] = "1"   # 铁律：沙箱常驻进程跨调用不落盘
    cmd = [officecli, "set", doc, "/", "--find", item["find"],
           "--replace", item["replace"], "--json"]
    p = subprocess.run(cmd, capture_output=True, timeout=300, env=env)
    out = p.stdout.decode("utf-8", "ignore")
    matched = 0
    try:
        matched = json.loads(out).get("matched", 0)
    except Exception:
        m = re.search(r"\((\d+)\s*matched\)", out)
        if m:
            matched = int(m.group(1))
    return p.returncode, matched, out, p.stderr.decode("utf-8", "ignore")


def do_rules(doc, source, rules_path, dry_run=False):
    with open(rules_path, encoding="utf-8-sig") as f:
        rules = json.load(f)
    reps = rules.get("replacements", [])
    officecli = find_officecli()
    if not officecli:
        print("[FAIL] 未找到 officecli，请确认已安装")
        return 2

    print("=== 模板改版替换（%d 条）===" % len(reps))
    n_fail = n_skip = 0
    for i, item in enumerate(reps, 1):
        label = item.get("label") or item["find"][:20]
        if dry_run:
            print("  [%d/%d] (dry-run) %s: %r → %r" %
                  (i, len(reps), label, item["find"], item["replace"]))
            continue
        rc, matched, out, err = run_replace(doc, item, officecli)
        expect = item.get("expect", -1)
        bad = rc != 0 or (expect >= 0 and matched != expect)
        lvl = "FAIL" if bad else ("SKIP" if matched == 0 else "PASS")
        if lvl == "FAIL":
            n_fail += 1
        elif lvl == "SKIP":
            n_skip += 1
        print("  [%s] %d/%d %s: matched=%d%s" %
              (lvl, i, len(reps), label, matched,
               "" if expect < 0 else " (期望 %d)" % expect))
        if bad:
            print("        stdout: %s" % out.strip()[:300])
            if err.strip():
                print("        stderr: %s" % err.strip()[:300])

    # 验证层
    xml = read_xml(doc)
    paras = para_texts(xml)
    full = "\n".join(t for _, t in paras)

    print("\n=== 替换后验证 ===")
    for item in rules.get("must_after", []):
        n = full.count(item["text"])
        lvl = "PASS" if n else "FAIL"
        if not n:
            n_fail += 1
        print("  [%s] 必含 %s: %d 处%s" % (lvl, item.get("label", ""), n,
                                          "" if n else " ← 未找到 " + repr(item["text"])))
    for item in rules.get("forbidden_after", []):
        n = full.count(item["text"])
        lvl = "FAIL" if n else "PASS"
        if n:
            n_fail += 1
        print("  [%s] 禁含 %s: %d 处%s" % (lvl, item.get("label", ""), n,
                                          " ← 仍有残留 " + repr(item["text"]) if n else ""))

    # 结构无损核对
    if source and os.path.isfile(source):
        s0, s1 = stats(source), stats(doc)
        diffs = [k for k in ("media", "blip", "tables") if s0[k] != s1[k]]
        print("  [%s] 结构无损: media %d→%d / blip %d→%d / 表格 %d→%d%s" %
              ("PASS" if not diffs else "FAIL",
               s0["media"], s1["media"], s0["blip"], s1["blip"],
               s0["tables"], s1["tables"],
               "" if not diffs else " ← 差异: " + ",".join(diffs)))
        if diffs:
            n_fail += 1

    print("\n=== 结论: %s（FAIL=%d / SKIP=%d）===" %
          ("通过" if n_fail == 0 else "未通过", n_fail, n_skip))
    print("后续必做：officecli validate + validate_doc.py + 关键页 screenshot 目检")
    print("REPORT_JSON: " + json.dumps(
        {"doc": os.path.abspath(doc), "pass": n_fail == 0,
         "fail": n_fail, "skip": n_skip, "replacements": len(reps)}, ensure_ascii=False))
    return 2 if n_fail else (1 if n_skip else 0)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True, help="待改版的新文件（通常是源文件的副本）")
    ap.add_argument("--source", help="源文件（用于结构无损比对）")
    ap.add_argument("--scan", action="store_true", help="敏感词扫描模式")
    ap.add_argument("--rules", help="rules.json 路径")
    ap.add_argument("--dry-run", action="store_true", help="只打印将执行的替换")
    a = ap.parse_args()
    if not os.path.isfile(a.doc):
        print("[FAIL] 文件不存在: %s" % a.doc)
        sys.exit(2)
    if a.scan or not a.rules:
        sys.exit(do_scan(a.doc, a.source))
    sys.exit(do_rules(a.doc, a.source, a.rules, a.dry_run))


if __name__ == "__main__":
    main()
