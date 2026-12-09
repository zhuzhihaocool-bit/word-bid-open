# -*- coding: utf-8 -*-
"""
validate_doc.py — 投标文件只读校验（zipfile 级，不打开 Word、不修改文件）

与 validate-bid.ps1（officecli 层）互补：本脚本在 ZIP/XML 层做结构化检查，
不依赖任何编辑器进程，可在文件被占用前后随时运行。

用法:
  python validate_doc.py --doc <docx路径> [--checks checks.json] [--report <report.json>] [--max-blanks N]

checks.json 格式（UTF-8，可省略）:
  {
    "must":      [{"label": "公司全称", "text": "某某资产评估土地房地产估价有限公司"}],
    "forbidden": [{"label": "旧项目名", "text": "总工会"}],
    "min_images": 3,
    "min_tables": 5
  }

内置检查（始终执行）:
  - 文件可打开、document.xml 存在
  - 剩余下划线空白 run（含 <w:tab/> 空档）计数，> max-blanks 判 FAIL
  - 残留占位符（xxxx/TODO/{{}}/（待/（需 等）
  - 图片数（a:blip）、表格数（w:tbl）统计

退出码: 0=全部通过；2=存在 FAIL
"""
import zipfile, re, json, sys, io, os, argparse
from html import unescape

PLACEHOLDER_RE = re.compile(r"(xxxx{2,}|XXXX{2,}|lorem|ipsum|<TODO>|TBD|\{\{.*?\}\}|（待|（需|（请填|待填写|待补充)", re.I)


def read_parts(path):
    parts = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name == "word/document.xml" or re.match(r"word/(header|footer)\d*\.xml$", name):
                parts[name] = z.read(name).decode("utf-8", "ignore")
    return parts


def text_of(xml):
    # 注意: <w:t[^>]*> 会误匹配 <w:tabs>/<w:tc> 等，必须要求紧跟 > 或空白
    return unescape("".join(re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", xml, re.S)))


def find_blanks(xml):
    """返回 [(上下文, 类型), ...]，类型: text=空文本run / tab=tab空档"""
    blanks = []
    for para in re.split(r"<w:p[ >/]", xml):
        ptext = re.sub(r"\s+", "", text_of(para))[:30]
        for rr in re.findall(r"<w:r(?:\s[^>]*)?>.*?</w:r>", para, re.S):
            if "<w:u " not in rr:
                continue
            ts = re.findall(r"<w:t(?:\s[^>]*)?>([^<]*)</w:t>", rr, re.S)
            txt = unescape("".join(ts))
            has_tab = "<w:tab" in rr
            if txt.strip() == "" and (len(txt) >= 2 or has_tab):
                blanks.append((ptext or "(空段落)", "tab空档" if has_tab else "空文本"))
    return blanks


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--checks", help="checks.json 路径（可选）")
    ap.add_argument("--report", help="报告 JSON 输出路径")
    ap.add_argument("--max-blanks", type=int, default=0, help="允许剩余下划线空白上限，默认 0")
    a = ap.parse_args()

    checks = {"must": [], "forbidden": [], "min_images": 0, "min_tables": 0}
    if a.checks:
        with open(a.checks, encoding="utf-8-sig") as f:
            checks.update(json.load(f))

    doc_abs = os.path.abspath(a.doc)
    results = []  # (level, label, detail)
    stats = {}

    try:
        parts = read_parts(doc_abs)
    except Exception as e:
        print("[FAIL] 文件无法读取: %r" % e)
        sys.exit(2)

    if "word/document.xml" not in parts:
        results.append(("FAIL", "文档结构", "缺少 word/document.xml"))
        doc_xml = ""
    else:
        doc_xml = parts["word/document.xml"]
        results.append(("PASS", "文档结构", "document.xml 可读 (%d KB)" % (len(doc_xml) // 1024)))

    full_text = "".join(text_of(x) for x in parts.values())

    # must / forbidden
    for m in checks.get("must", []):
        n = full_text.count(m["text"])
        results.append(("PASS" if n > 0 else "FAIL", "必含: %s" % m.get("label", m["text"][:15]),
                        "命中 %d 处" % n if n else "未找到: %r" % m["text"][:20]))
    for m in checks.get("forbidden", []):
        n = full_text.count(m["text"])
        results.append(("FAIL" if n > 0 else "PASS", "禁含: %s" % m.get("label", m["text"][:15]),
                        "命中 %d 处（残留！）" % n if n else "未命中"))

    # 下划线空白
    blanks = find_blanks(doc_xml)
    stats["blanks"] = len(blanks)
    if len(blanks) > a.max_blanks:
        uniq = []
        for ctx, kind in blanks:
            if (ctx, kind) not in uniq:
                uniq.append((ctx, kind))
        sample = "；".join("%s(%s)" % (c or "?", k) for c, k in uniq[:8])
        results.append(("FAIL", "剩余下划线空白",
                        "%d 处（上限 %d）：%s%s" % (len(blanks), a.max_blanks, sample, "…" if len(uniq) > 8 else "")))
    else:
        results.append(("PASS", "剩余下划线空白", "%d 处（≤上限 %d）" % (len(blanks), a.max_blanks)))

    # 占位符
    ph = PLACEHOLDER_RE.findall(full_text)
    results.append(("FAIL" if ph else "PASS", "残留占位符",
                    "命中: %s" % ", ".join(sorted(set(ph))[:6]) if ph else "未发现"))

    # 图片 / 表格统计
    n_img = len(re.findall(r"<a:blip\b", doc_xml))
    n_tbl = len(re.findall(r"<w:tbl>", doc_xml))
    stats.update({"images": n_img, "tables": n_tbl, "chars": len(full_text)})
    if checks.get("min_images") and n_img < checks["min_images"]:
        results.append(("FAIL", "图片数", "%d 张 < 要求 %d" % (n_img, checks["min_images"])))
    elif checks.get("min_images"):
        results.append(("PASS", "图片数", "%d 张 ≥ 要求 %d" % (n_img, checks["min_images"])))
    if checks.get("min_tables") and n_tbl < checks["min_tables"]:
        results.append(("FAIL", "表格数", "%d 个 < 要求 %d" % (n_tbl, checks["min_tables"])))
    elif checks.get("min_tables"):
        results.append(("PASS", "表格数", "%d 个 ≥ 要求 %d" % (n_tbl, checks["min_tables"])))

    n_fail = sum(1 for lv, _, _ in results if lv == "FAIL")
    print("=== validate_doc 报告 ===")
    print("文件: %s" % doc_abs)
    for lv, label, detail in results:
        print("[%s] %s — %s" % (lv, label, detail))
    print("--- 统计: 图片 %d 张 / 表格 %d 个 / 提取文本 %d 字 / 下划线空白 %d 处" %
          (n_img, n_tbl, len(full_text), len(blanks)))
    print("=== 结论: %s（FAIL=%d）" % ("通过" if n_fail == 0 else "未通过", n_fail))
    report = {"doc": doc_abs, "pass": n_fail == 0, "stats": stats,
              "results": [{"level": lv, "label": lb, "detail": dt} for lv, lb, dt in results],
              "blank_samples": ["%s|%s" % (c, k) for c, k in blanks[:20]]}
    js = json.dumps(report, ensure_ascii=False)
    print("REPORT_JSON: %s" % js)
    if a.report:
        with open(a.report, "w", encoding="utf-8") as f:
            f.write(js)
    sys.exit(2 if n_fail else 0)


if __name__ == "__main__":
    main()
