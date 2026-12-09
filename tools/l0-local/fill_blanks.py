# -*- coding: utf-8 -*-
"""
fill_blanks.py — 投标文件下划线空白填充（纯 edsdk 链路，上下文测量法）

原理（实测 editor_sdk 行为得出，勿凭想象修改）:
  - doc_resolve_document_structure 只有 Paragraph/Heading/Table 节点（text 仅 preview），
    不含 run 级信息 → 不能按 run 扫描
  - doc_find 返回 begin/end（GCP 坐标）+ related_text（前后各30字，[匹配文本]标记）
  - 下划线空白在 related_text 里表现为连续空格 → 测量长度即得空白 GCP 范围
  - doc_get_text_property 可读该位置下划线属性（防止误填装饰段）
  - doc_replace_text 范围替换继承原格式；替换后回读校验，必要时补下划线

用法:
  python fill_blanks.py --doc <docx> --fills <fills.json> [--dry-run] [--report <report.json>]

fills.json 条目:
  {"tag":"报价大写","anchor":"（大写）","labels":["元整"],"values":["肆万元整"]}
      ↑ labels 模式：填在锚点之后、每个 label 之前的空白
  {"tag":"报价小写","anchor":"（¥","until":"元）","value":"40265.00"}
      ↑ after 模式：填锚点后第一个空白；until 校验空白后紧跟的文本，防错位
  通用可选: occurrence(锚点第N处,默认0) / allow_no_underline(默认false)

铁律:
  - 必须先 --dry-run 看 preview 确认目标，再实填
  - 已填值两侧的下划线装饰段不是目标——它们会在 preview 里现形
  - 全程只用 edsdk；结束 save_file + close_file；--dry-run 不修改不保存

退出码: 0=全部 PASS；1=存在 SKIP；2=存在 FAIL
"""
import subprocess, json, sys, io, os, re, argparse, glob

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="ignore")
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="ignore")


def _find_edsdk():
    """edsdk.py 自动发现（2026-10-17 修复：插件改名 workbuddy-local-office-edit + 版本目录）。
    优先级：EDSDK_PATH 环境变量 → 已知安装位置 → 用户级插件缓存 glob（取最新）。"""
    env = os.environ.get("EDSDK_PATH")
    if env and os.path.exists(env):
        return env
    candidates = [
        r"D:/Program Files (x86)/WorkBuddy/resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/workbuddy-local-office-edit/edsdk.py",
        r"D:/Program Files (x86)/WorkBuddy/resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/tencent-local-office-edit/edsdk.py",
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    hits = []
    for pat in (
        os.path.expanduser("~/.workbuddy/plugins/cache/workbuddy-builtin/skill-workbuddy-local-office-edit/*/edsdk.py"),
        os.path.expanduser("~/.workbuddy/plugins/cache/workbuddy-builtin/skill-tencent-local-office-edit/*/edsdk.py"),
    ):
        hits.extend(glob.glob(pat))
    if hits:
        hits.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        return hits[0]
    return ""


DEFAULT_ED = _find_edsdk()
WS = "[ \t\u3000]"


class Edsdk:
    def __init__(self, ed_path):
        self.ed = ed_path

    def call(self, tool, args):
        p = subprocess.run(
            [sys.executable, self.ed, "call", tool, "--json", json.dumps(args, ensure_ascii=False)],
            capture_output=True, timeout=180)
        out = p.stdout.decode("utf-8", "ignore")
        try:
            return json.loads(out)
        except Exception:
            return {"_raw": out[:300], "_err": p.stderr.decode("utf-8", "ignore")[:200]}


def parse_related(related, match_text):
    """related_text 拆成 (前文, 后文)。找不到标记返回 (None, None)。"""
    if not related:
        return None, None
    marker = "[%s]" % match_text
    i = related.find(marker)
    if i < 0:
        return None, None
    return related[:i], related[i + len(marker):]


def leading_ws_len(s):
    m = re.match(WS + "+", s or "")
    return len(m.group(0)) if m else 0


def trailing_ws_len(s):
    m = re.search(WS + "+$", s or "")
    return len(m.group(0)) if m else 0


def is_underlined(ed, fid, idx):
    """读某位置的下划线属性。True/线型字符串→是；False/None→否（未知按否处理）。"""
    r = ed.call("doc_get_text_property", {"file_id": fid, "idx": idx})
    u = r.get("underline")
    return bool(u) and u != "none", r


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--fills", required=True)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--report")
    ap.add_argument("--edsdk", default=os.environ.get("EDSDK_PATH", DEFAULT_ED))
    a = ap.parse_args()

    with open(a.fills, encoding="utf-8-sig") as f:
        fills = json.load(f)

    doc_abs = os.path.abspath(a.doc)
    ed = Edsdk(a.edsdk)
    r = ed.call("open_file", {"file_path": doc_abs, "open_with_existing": True})
    fid = r.get("file_id")
    if not fid:
        m = re.search(r"file_id=([^\r\n]+)", r.get("_raw", ""))
        fid = m.group(1).strip() if m else doc_abs
    if not fid:
        print("FAIL open_file: %s" % json.dumps(r, ensure_ascii=False)[:200])
        sys.exit(2)

    items, log = [], []
    n_pass = n_skip = n_fail = 0

    for item in fills:
        tag = item.get("tag") or (item.get("anchor") or "")[:12]
        anchor = item.get("anchor") or ""
        status, detail = "FAIL", "未执行"
        try:
            loc = ed.call("doc_find", {"file_id": fid, "text": anchor})
            locs = loc.get("locations") or []
            occ = int(item.get("occurrence", 0))
            if len(locs) <= occ:
                status, detail = "SKIP", "锚点未找到(第%d处): %r" % (occ, anchor[:20])
            else:
                L0 = locs[occ]
                anchor_end = L0["end"]
                prefix, suffix = parse_related(L0.get("related_text") or "", anchor)
                targets = []   # [( (begin,end), value, ctx )]
                if item.get("labels"):
                    labels, values = item["labels"], item.get("values") or []
                    if len(labels) != len(values):
                        raise ValueError("labels 与 values 数量不一致")
                    for lab, val in zip(labels, values):
                        ll = ed.call("doc_find", {"file_id": fid, "text": lab}).get("locations") or []
                        cand = [x for x in ll if x["begin"] >= anchor_end]
                        if not cand:
                            status, detail = "SKIP", "label %r 未在锚点后找到" % lab
                            break
                        c = cand[0]
                        pre, _ = parse_related(c.get("related_text") or "", lab)
                        wl = trailing_ws_len(pre)
                        if wl == 0:
                            status, detail = "SKIP", "label %r 前无空白（可能已填）" % lab
                            break
                        ctx = ("…" + (pre or "")[-10:] + "□" ) if pre else "□"
                        targets.append(((c["begin"] - wl, c["begin"]), val, ctx))
                else:
                    wl = leading_ws_len(suffix)
                    if wl == 0:
                        status, detail = "SKIP", "锚点后无空白（可能已填或需换锚点）"
                    else:
                        until = item.get("until")
                        if until and not (suffix or "")[wl:].replace(" ", "").startswith(until):
                            status, detail = "SKIP", "until 不匹配: 空白后是 %r" % (suffix or "")[wl:wl + 12]
                        else:
                            ctx = ("…" + (prefix or "")[-10:] if prefix else "") + "□" + (until or ((suffix or "")[wl:wl + 8] + "…"))
                            targets.append(((anchor_end, anchor_end + wl), item.get("value", ""), ctx))

                if status not in ("SKIP",):
                    ok_all, confirmed, notes = True, True, []
                    for (b, e), val, ctx in sorted(targets, key=lambda x: x[0][0], reverse=True):
                        under, _raw = is_underlined(ed, fid, b)
                        if not under and not item.get("allow_no_underline"):
                            ok_all = False
                            status, detail = "SKIP", "空白处无下划线属性(疑似装饰段/普通空白) ctx=%s" % ctx
                            break
                        if a.dry_run:
                            continue
                        rr = ed.call("doc_replace_text", {"file_id": fid,
                                    "ranges": [{"begin": b, "end": e}], "text": val})
                        if rr.get("error") or rr.get("_err"):
                            ok_all = False
                            detail = "replace 失败: %s" % json.dumps(rr, ensure_ascii=False)[:120]
                            break
                        if isinstance(val, str) and val.strip():
                            vf = ed.call("doc_find", {"file_id": fid, "text": val})
                            if not (vf.get("locations") or []):
                                confirmed = False
                            under2, _ = is_underlined(ed, fid, b)
                            if not under2:
                                fx = ed.call("doc_update_text_property", {"file_id": fid,
                                             "ranges": [{"begin": b, "end": b + len(val)}],
                                             "underline": True})
                                notes.append("补下划线" + ("ok" if not (fx.get("error") or fx.get("_err")) else "失败"))
                    if ok_all:
                        status = "PASS"
                        detail = "%s填充 %d 处%s%s [%s]" % (
                            "探测:" if a.dry_run else "", len(targets),
                            ("，" + "，".join(notes)) if notes else "",
                            "" if a.dry_run else ("，已回读确认" if confirmed else "，回读未确认(跑 validate_doc 复核)"),
                            " | ".join(ctx for _, _, ctx in targets[:3]))
        except Exception as e:
            status, detail = "FAIL", "异常: %r" % e

        items.append({"tag": tag, "anchor": anchor[:20], "status": status, "detail": detail})
        log.append("[%s] %s — %s" % (status, tag, detail))
        if status == "PASS":
            n_pass += 1
        elif status == "SKIP":
            n_skip += 1
        else:
            n_fail += 1

    saved = closed = False
    if not a.dry_run:
        rs = ed.call("save_file", {"file_id": fid})
        saved = not (rs.get("error") or rs.get("_err"))
    rc = ed.call("close_file", {"file_id": fid})
    closed = not (rc.get("error") or rc.get("_err"))

    report = {"doc": doc_abs, "dry_run": a.dry_run, "saved": saved, "closed": closed,
              "summary": {"pass": n_pass, "skip": n_skip, "fail": n_fail}, "items": items}
    for line in log:
        print(line)
    print("=== 汇总: PASS=%d SKIP=%d FAIL=%d%s%s" % (n_pass, n_skip, n_fail,
          " saved" if saved else " NOT-SAVED", " closed" if closed else " NOT-CLOSED"))
    js = json.dumps(report, ensure_ascii=False)
    print("REPORT_JSON: %s" % js)
    if a.report:
        with open(a.report, "w", encoding="utf-8") as f:
            f.write(js)
    sys.exit(2 if n_fail else (1 if n_skip else 0))


if __name__ == "__main__":
    main()
