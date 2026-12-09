# -*- coding: utf-8 -*-
"""
structure_setup.py — 标题级别 / 分节符 / 页码 起始设置（纯 edsdk 链路）

用法:
  python structure_setup.py --doc <docx> --config <setup.json> [--dry-run] [--report <report.json>]

setup.json（三组操作按序执行：headings → section_break → page_number，因为分节符会使节索引后移）:
  {
    "headings": [
      {"match": "投标书", "level": 1, "occurrence": 0},
      {"match": "1.1 资质索引对照表", "level": 2}
    ],
    "section_break_before": {"anchor": "附件1", "occurrence": 0, "start_type": "new_page"},
    "page_number": {"position": "center", "format": "decimal", "start": 1,
                    "continue_from_prev": false, "scope": "from_here", "section_index": 1}
  }

规则:
  - headings: doc_find 定位 → paragraph_id → doc_modify_paragraph {heading_lvl: 1..9}；
    level 取值 1~9=Heading1..9，10=正文(Normal)，11=Title，12=Subtitle
  - section_break_before: 在锚点所在段落起始坐标插入分节符（doc_insert_section_break）；
    段落起点由 doc_resolve 的节点范围确定（覆盖锚点 begin 的最小节点）
  - page_number: doc_set_page_number 直传（position/format/start/continue_from_prev/scope/
    section_index/skip_first_page）；注意与 doc_insert_footer 互斥（会清空页脚文本）
  - 完成后回读 doc_get_outline / doc_list_sections 供核验；全程 edsdk，结束 save+close

退出码: 0=全部 PASS；1=有 SKIP；2=有 FAIL
"""
import os, sys, json, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from edsdk_client import Edsdk, load_json, emit

HEADING_NAMES = {1: "Heading1", 2: "Heading2", 3: "Heading3", 4: "Heading4",
                 5: "Heading5", 6: "Heading6", 7: "Heading7", 8: "Heading8", 9: "Heading9",
                 10: "Normal", 11: "Title", 12: "Subtitle"}


def paragraph_start_of(ed, fid, pos):
    """返回覆盖 pos 的最小段落/标题节点的 start_index；找不到返回 None。"""
    nodes = ed.call("doc_resolve_document_structure", {"file_id": fid}).get("nodes") or []
    best = None
    for n in nodes:
        s, e = n.get("start_index"), n.get("end_index")
        if s is None or e is None:
            continue
        if s <= pos <= e and n.get("type") in ("Paragraph", "Heading", "Title", "Subtitle"):
            if best is None or (e - s) < (best.get("end_index") - best.get("start_index")):
                best = n
    return (best or {}).get("start_index")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--config", required=True)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--report")
    ap.add_argument("--edsdk", default=None)
    a = ap.parse_args()

    cfg = load_json(a.config)
    ed = Edsdk(a.edsdk)
    fid = ed.open(a.doc)
    if not fid:
        print("FAIL open_file 失败")
        sys.exit(2)

    items, log = [], []
    n_pass = n_skip = n_fail = 0

    def record(tag, status, detail):
        nonlocal n_pass, n_skip, n_fail
        items.append({"tag": tag, "status": status, "detail": detail})
        log.append("[%s] %s — %s" % (status, tag, detail))
        if status == "PASS":
            n_pass += 1
        elif status == "SKIP":
            n_skip += 1
        else:
            n_fail += 1

    # ---- 1. headings ----
    for h in cfg.get("headings", []):
        tag = "标题:%s" % (h.get("match") or "")[:14]
        try:
            loc = ed.call("doc_find", {"file_id": fid, "text": h.get("match") or ""})
            locs = loc.get("locations") or []
            occ = int(h.get("occurrence", 0))
            if len(locs) <= occ:
                record(tag, "SKIP", "锚点未找到(第%d处)" % occ)
                continue
            pid = locs[occ].get("paragraph_id")
            lvl = int(h.get("level", 1))
            if a.dry_run:
                record(tag, "PASS", "探测:paragraph_id=%s → %s" % (pid, HEADING_NAMES.get(lvl, lvl)))
                continue
            if not pid:
                record(tag, "SKIP", "doc_find 未返回 paragraph_id，无法精确定位段落")
                continue
            rr = ed.call("doc_modify_paragraph", {"file_id": fid, "paragraph_id": pid, "heading_lvl": lvl})
            if rr.get("error") or rr.get("_err"):
                record(tag, "FAIL", "modify_paragraph 失败: %s" % json.dumps(rr, ensure_ascii=False)[:120])
            else:
                record(tag, "PASS", "已设为 %s (paragraph_id=%s)" % (HEADING_NAMES.get(lvl, lvl), pid))
        except Exception as e:
            record(tag, "FAIL", "异常: %r" % e)

    # ---- 2. section break ----
    sb = cfg.get("section_break_before")
    if sb:
        tag = "分节符:%s" % (sb.get("anchor") or "")[:14]
        try:
            loc = ed.call("doc_find", {"file_id": fid, "text": sb.get("anchor") or ""})
            locs = loc.get("locations") or []
            occ = int(sb.get("occurrence", 0))
            if len(locs) <= occ:
                record(tag, "SKIP", "锚点未找到(第%d处)" % occ)
            else:
                pstart = paragraph_start_of(ed, fid, locs[occ]["begin"])
                if pstart is None:
                    record(tag, "SKIP", "未能定位锚点所在段落起点")
                elif a.dry_run:
                    record(tag, "PASS", "探测:将在段落起点 idx=%d 插入分节符(%s)" % (
                        pstart, sb.get("start_type", "new_page")))
                else:
                    args = {"file_id": fid, "idx": pstart}
                    if sb.get("start_type"):
                        args["start_type"] = sb["start_type"]
                    rr = ed.call("doc_insert_section_break", args)
                    if rr.get("error") or rr.get("_err"):
                        record(tag, "FAIL", "insert_section_break 失败: %s" % json.dumps(rr, ensure_ascii=False)[:120])
                    else:
                        record(tag, "PASS", "已在 idx=%d 插入分节符" % pstart)
        except Exception as e:
            record(tag, "FAIL", "异常: %r" % e)

    # ---- 3. page number ----
    pn = cfg.get("page_number")
    if pn:
        tag = "页码"
        try:
            if a.dry_run:
                record(tag, "PASS", "探测:doc_set_page_number %s" % json.dumps(pn, ensure_ascii=False))
            else:
                args = {"file_id": fid}
                args.update({k: v for k, v in pn.items() if k in (
                    "position", "format", "start", "continue_from_prev",
                    "scope", "section_index", "section_id", "skip_first_page")})
                rr = ed.call("doc_set_page_number", args)
                if rr.get("error") or rr.get("_err"):
                    record(tag, "FAIL", "set_page_number 失败: %s" % json.dumps(rr, ensure_ascii=False)[:120])
                else:
                    secs = ed.call("doc_list_sections", {"file_id": fid})
                    record(tag, "PASS", "页码字段已写入（当前共 %s 节）" % (secs.get("total") or "?"))
        except Exception as e:
            record(tag, "FAIL", "异常: %r" % e)

    # ---- 回读核验 ----
    verify = {}
    try:
        ol = ed.call("doc_get_outline", {"file_id": fid})
        verify["outline_titles"] = [(t.get("title"), t.get("level")) for t in (ol.get("items") or [])][:12]
        secs = ed.call("doc_list_sections", {"file_id": fid})
        verify["sections_total"] = secs.get("total")
    except Exception:
        pass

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
    if verify.get("outline_titles"):
        print("=== 回读大纲: %s" % verify["outline_titles"])
    rep = {"doc": os.path.abspath(a.doc), "dry_run": a.dry_run, "saved": saved, "closed": closed,
           "summary": {"pass": n_pass, "skip": n_skip, "fail": n_fail},
           "items": items, "verify": verify}
    emit(rep, a.report, n_fail, n_skip)


if __name__ == "__main__":
    main()
