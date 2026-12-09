# -*- coding: utf-8 -*-
"""
table_fill.py — 批量填写 docx 表格单元格（纯 edsdk 链路，doc_set_table_cells）

用法:
  python table_fill.py --doc <docx> --fills <tablefills.json> [--dry-run] [--report <report.json>]

tablefills.json 条目:
  [
    {"tag": "报价一览表",
     "table": {"index": 0},                      ← 或 {"header_match": "序号"}（匹配表头预览文本）
     "cells": [
        {"row": 2, "col": 2, "text": "评估服务费"},
        {"row": 2, "col": 3, "text": "40265"}
     ]}
  ]

规则:
  - row/col 均 1-based；text 传非空=整体替换单元格文本，传 ""=清空
  - 表格定位：table_id 优先（8字符稳定标识）；旧文档 table_id 为 "tbl:..." 形式时自动改用 idx=table_start
  - header_match 在 first_row_texts 里做子串匹配，配合 index 过滤后的第 N 张
  - dry-run 会列出全部表格（index/表头预览/行列数）并校验目标行列是否存在
  - 铁律（来自 edsdk 文档）：改表格内容统一用 doc_set_table_cells，禁止 GCP 坐标类工具改表格

退出码: 0=全部 PASS；1=有 SKIP；2=有 FAIL
"""
import os, sys, json, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from edsdk_client import Edsdk, load_json, emit


def list_tables(ed, fid):
    r = ed.call("doc_list_tables", {"file_id": fid})
    return r.get("tables") or [], r


def pick_table(tables, spec):
    """返回 (table, note)。spec: {"index": i} 或 {"header_match": "xx"}，可组合。"""
    if not tables:
        return None, "文档中无表格"
    cands = tables
    hm = spec.get("header_match")
    if hm:
        cands = [t for t in cands if any(hm in (x or "") for x in (t.get("first_row_texts") or []))]
        if not cands:
            return None, "无表头含 %r 的表格" % hm
    idx = spec.get("index")
    if idx is not None:
        if idx >= len(cands):
            return None, "index=%d 超出过滤后表格数 %d" % (idx, len(cands))
        return cands[idx], ""
    if len(cands) == 1:
        return cands[0], ""
    return None, "匹配到 %d 张表，请加 index 指定" % len(cands)


def table_locator(tbl):
    """返回 (locator_args, note)。优先稳定 table_id，"tbl:..." 形式回退 idx。"""
    tid = tbl.get("table_id") or ""
    if tid and not tid.startswith("tbl:"):
        return {"table_id": tid}, "table_id=%s" % tid
    return {"idx": tbl.get("table_start")}, "idx=table_start(%s)" % tbl.get("table_start")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--fills", required=True)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--report")
    ap.add_argument("--edsdk", default=None)
    a = ap.parse_args()

    fills = load_json(a.fills)
    ed = Edsdk(a.edsdk)
    fid = ed.open(a.doc)
    if not fid:
        print("FAIL open_file 失败")
        sys.exit(2)

    items, log = [], []
    n_pass = n_skip = n_fail = 0

    for item in fills:
        tag = item.get("tag") or "表格"
        status, detail = "FAIL", "未执行"
        try:
            tables, _raw = list_tables(ed, fid)
            if a.dry_run and not log:
                for t in tables:
                    log.append("[INFO] 表[%d] %d行×%d列 表头: %s" % (
                        t.get("index", 0), t.get("row_count", 0), t.get("col_count", 0),
                        " | ".join((t.get("first_row_texts") or [])[:4])))
            tbl, note = pick_table(tables, item.get("table") or {})
            if tbl is None:
                status, detail = "SKIP", note
            else:
                loc_args, loc_note = table_locator(tbl)
                nr, nc = tbl.get("row_count", 0), tbl.get("col_count", 0)
                bad = [c for c in item.get("cells", [])
                       if not (1 <= int(c.get("row", 0)) <= nr and 1 <= int(c.get("col", 0)) <= nc)]
                if bad:
                    status, detail = "SKIP", "行列越界(表%d行×%d列): %s" % (
                        nr, nc, json.dumps(bad[:2], ensure_ascii=False))
                elif a.dry_run:
                    status = "PASS"
                    detail = "探测:%s 表[%s] %d 个单元格待填: %s" % (
                        loc_note, tag, len(item.get("cells", [])),
                        "；".join("r%dc%d=%s" % (c["row"], c["col"], (c.get("text") or "")[:10])
                                  for c in item.get("cells", [])[:4]))
                else:
                    payload = dict(loc_args)
                    payload["file_id"] = fid
                    payload["cells"] = [{"row": int(c["row"]), "col": int(c["col"]), "text": c.get("text", "")}
                                        for c in item.get("cells", [])]
                    rr = ed.call("doc_set_table_cells", payload)
                    if rr.get("error") or rr.get("_err"):
                        status, detail = "FAIL", "set_table_cells 失败: %s" % json.dumps(rr, ensure_ascii=False)[:120]
                    else:
                        status = "PASS"
                        detail = "%s 表[%s] 已填 %d 格" % (loc_note, tag, len(payload["cells"]))
        except Exception as e:
            status, detail = "FAIL", "异常: %r" % e

        items.append({"tag": tag, "status": status, "detail": detail})
        log.append("[%s] %s — %s" % (status, tag, detail))
        if status == "PASS":
            n_pass += 1
        elif status == "SKIP":
            n_skip += 1
        else:
            n_fail += 1

    if a.dry_run:
        saved = False
        _, closed = ed.finish(fid, save=False)
    else:
        saved, closed = ed.finish(fid, save=True)

    for line in log:
        print(line)
    print("=== 汇总: PASS=%d SKIP=%d FAIL=%d%s%s" % (n_pass, n_skip, n_fail,
          " saved" if saved else ("（dry-run 未保存）" if a.dry_run else " NOT-SAVED"),
          " closed" if closed else " NOT-CLOSED"))
    emit({"doc": os.path.abspath(a.doc), "dry_run": a.dry_run, "saved": saved, "closed": closed,
          "summary": {"pass": n_pass, "skip": n_skip, "fail": n_fail}, "items": items},
         a.report, n_fail, n_skip)


if __name__ == "__main__":
    main()
