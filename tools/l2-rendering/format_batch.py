# -*- coding: utf-8 -*-
"""
format_batch.py — docx 整册格式统一刷（markdown 生成路线的收官工序）

背景：用 `officecli create + add / --type markdown` 生成的文档，段落样式来自
Word 内置 Heading/Normal，字体、缩进、行距不统一；手动逐段 set 既慢又易漏。
本脚本读取 document.xml，按"标题/正文/表格"三类批量生成 officecli batch
JSON，一次调用完成全册格式统一。

用法:
  # 第一步：生成 batch JSON（dry 分析，打印段落/表格统计与占位符位置）
  python format_batch.py --doc <docx> --out batch.json [--signs "公司名|日期"] [--stats]

  # 第二步：执行（必须加 OFFICECLI_NO_AUTO_RESIDENT=1 前缀）
  OFFICECLI_NO_AUTO_RESIDENT=1 officecli batch <docx> --input batch.json
  # 第三步：officecli validate <docx> 验证

格式约定（国网标书通用）:
  - 标题段（heading*）：宋体 12pt 加粗黑色，无首行缩进，1.5 倍行距，段前后 0
  - 正文段：宋体 12pt（小四），首行缩进 2 字符，1.5 倍行距，黑色
  - 表格：全部单元格宋体 10.5pt（五号），表头行加粗
  - --signs 传入的文本段落（如落款公司名/日期）：右对齐、无缩进

关键约束（教训）:
  - batch 是原子操作：任一条失败全部回滚，先看返回的 succeeded/failed 计数
  - officecli 必须加 OFFICECLI_NO_AUTO_RESIDENT=1 前缀（常驻模式跨调用不落盘）
  - 表格格式必须写到 tc 级（tbl/tr 级不支持 font/size/bold）
  - 若要保留 markdown 里的 **加粗** 内联格式，不要给普通段落传 bold=false
    （本脚本默认不传 bold，保留段内混合格式；标题强制 bold=true）
"""
import argparse
import json
import sys
import zipfile
from xml.etree import ElementTree as ET

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# ---- 格式参数（可用命令行覆盖）----
DEF = {
    "font": "宋体",
    "body_size": "12pt",     # 小四
    "head_size": "12pt",     # 标题同为小四号，靠加粗区分（国网惯例）
    "table_size": "10.5pt",  # 五号
    "line": "1.5x",
    "color": "#000000",
}


def analyze(docx):
    """扫描 body 顶层元素，返回段落列表与表格列表。"""
    z = zipfile.ZipFile(docx)
    root = ET.fromstring(z.read("word/document.xml"))
    body = root.find(W + "body")
    paras, tbls = [], []
    pidx = tidx = 0
    for el in body:
        if el.tag == W + "p":
            pidx += 1
            style = ""
            pPr = el.find(W + "pPr")
            if pPr is not None:
                ps = pPr.find(W + "pStyle")
                if ps is not None:
                    style = ps.get(W + "val") or ""
            text = "".join(t.text or "" for t in el.iter(W + "t"))
            paras.append({"path": "/body/p[%d]" % pidx, "style": style, "text": text})
        elif el.tag == W + "tbl":
            tidx += 1
            rows = el.findall(W + "tr")
            ncols = [len(r.findall(W + "tc")) for r in rows]
            tbls.append({"path": "/body/tbl[%d]" % tidx, "rows": len(rows), "cols": ncols})
    return paras, tbls


def make_batch(paras, tbls, signs=None, cfg=None):
    cfg = {**DEF, **(cfg or {})}
    signs = signs or set()
    cmds = []
    for p in paras:
        st = p["style"].lower()
        is_heading = st.startswith("heading") or "title" in st
        if is_heading:
            props = {"font": cfg["font"], "size": cfg["head_size"], "bold": "true",
                     "color": cfg["color"], "lineSpacing": cfg["line"], "lineRule": "auto",
                     "firstLineIndent": "0pt", "spaceBefore": "0pt", "spaceAfter": "0pt"}
        else:
            # 正文：不传 bold，保留 markdown **加粗** 的内联格式
            props = {"font": cfg["font"], "size": cfg["body_size"], "color": cfg["color"],
                     "firstLineChars": 200, "lineSpacing": cfg["line"], "lineRule": "auto"}
        if p["text"].strip() in signs:
            props["firstLineChars"] = 0
            props["firstLineIndent"] = "0pt"
            props["align"] = "right"
        cmds.append({"command": "set", "path": p["path"], "props": props})

    for t in tbls:
        for r in range(1, t["rows"] + 1):
            for c in range(1, t["cols"][r - 1] + 1):
                cmds.append({"command": "set", "path": "%s/tr[%d]/tc[%d]" % (t["path"], r, c),
                             "props": {"font": cfg["font"], "size": cfg["table_size"],
                                       "firstLineIndent": "0pt"}})
        for c in range(1, t["cols"][0] + 1):
            cmds.append({"command": "set", "path": "%s/tr[1]/tc[%d]" % (t["path"], c),
                         "props": {"bold": "true"}})
    return cmds


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--out", required=True, help="batch JSON 输出路径")
    ap.add_argument("--signs", default="", help="右对齐落款段落文本，| 分隔")
    ap.add_argument("--body-size", default=DEF["body_size"])
    ap.add_argument("--head-size", default=DEF["head_size"])
    ap.add_argument("--table-size", default=DEF["table_size"])
    ap.add_argument("--stats", action="store_true", help="打印全部段落路径与文本预览")
    a = ap.parse_args()

    signs = set(x for x in a.signs.split("|") if x)
    cfg = {"body_size": a.body_size, "head_size": a.head_size, "table_size": a.table_size}
    paras, tbls = analyze(a.doc)
    print("[分析] 段落 %d | 表格 %d" % (len(paras), len(tbls)))
    for t in tbls:
        print("  %s rows=%d cols=%s" % (t["path"], t["rows"], t["cols"]))
    for p in paras:
        if p["text"].strip().startswith("〔IMG"):
            print("  [占位符] %s %s" % (p["path"], p["text"][:24]))
    if a.stats:
        for p in paras:
            print("  %s [%s] %s" % (p["path"], p["style"], p["text"][:50]))

    cmds = make_batch(paras, tbls, signs, cfg)
    with open(a.out, "w", encoding="utf-8") as f:
        json.dump(cmds, f, ensure_ascii=False)
    print("[PASS] batch 已写出: %s (%d 条)" % (a.out, len(cmds)))
    print("下一步: OFFICECLI_NO_AUTO_RESIDENT=1 officecli batch \"%s\" --input \"%s\"" % (a.doc, a.out))


if __name__ == "__main__":
    main()
