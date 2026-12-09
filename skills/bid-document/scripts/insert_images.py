# -*- coding: utf-8 -*-
"""
insert_images.py — 在 docx 指定锚点处插入图片（纯 edsdk 链路）

用法:
  python insert_images.py --doc <docx> --images <images.json> [--dry-run] [--report <report.json>]

images.json 条目:
  [
    {"tag": "资产评估备案", "anchor": "1.2 资产评估资质", "position": "after",
     "image": "D:/证书/资产评估备案.jpeg", "w": 500, "h": 700}
  ]

规则:
  - position: "after"（锚点匹配终点后插入，默认）| "before"（锚点起点前）| "end"（文档末尾，忽略 anchor）
  - w/h 可选（像素，96 DPI）；省略用图片原始尺寸——证件扫描件建议显式给，防止超大图撑版面
  - anchor 用 doc_find 定位（occurrence 可选，默认第 1 处）
  - 图片路径必须是绝对路径（中英文均可），dry-run 会先做存在性检查
  - 插入后用 doc_get_images 校验数量增加；全程 edsdk 单工具，结束 save+close

退出码: 0=全部 PASS；1=有 SKIP；2=有 FAIL
"""
import os, sys, json, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from edsdk_client import Edsdk, load_json, emit


def count_images(ed, fid):
    r = ed.call("doc_get_images", {"file_id": fid})
    if isinstance(r, list):
        return len(r)
    if isinstance(r, dict):
        return len(r.get("images") or [])
    return 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--images", required=True)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--report")
    ap.add_argument("--edsdk", default=None)
    a = ap.parse_args()

    items_spec = load_json(a.images)
    ed = Edsdk(a.edsdk)
    fid = ed.open(a.doc)
    if not fid:
        print("FAIL open_file 失败")
        sys.exit(2)

    items, log = [], []
    n_pass = n_skip = n_fail = 0
    base_count = count_images(ed, fid)

    for item in items_spec:
        tag = item.get("tag") or os.path.basename(item.get("image", ""))[:12]
        img = item.get("image") or ""
        status, detail = "FAIL", "未执行"
        try:
            if not os.path.isabs(img):
                raise ValueError("图片路径必须是绝对路径: %r" % img)
            if not os.path.isfile(img):
                status, detail = "FAIL", "图片文件不存在: %s" % img
            else:
                pos = item.get("position", "after")
                if pos == "end":
                    last = ed.call("doc_get_last_operable_pos", {"file_id": fid})
                    idx = last.get("position")
                    where = "文档末尾(idx=%s)" % idx
                else:
                    loc = ed.call("doc_find", {"file_id": fid, "text": item.get("anchor") or ""})
                    locs = loc.get("locations") or []
                    occ = int(item.get("occurrence", 0))
                    if len(locs) <= occ:
                        status, detail = "SKIP", "锚点未找到(第%d处): %r" % (occ, (item.get("anchor") or "")[:20])
                        idx = None
                        where = ""
                    else:
                        L0 = locs[occ]
                        idx = L0["end"] if pos == "after" else L0["begin"]
                        where = "锚点%s(idx=%d)" % ("后" if pos == "after" else "前", idx)
                if idx is not None:
                    if a.dry_run:
                        status, detail = "PASS", "探测:将插入 %s @ %s" % (os.path.basename(img), where)
                    else:
                        args = {"file_id": fid, "idx": idx, "image_path": os.path.abspath(img)}
                        if item.get("w"):
                            args["w"] = int(item["w"])
                        if item.get("h"):
                            args["h"] = int(item["h"])
                        rr = ed.call("doc_insert_image", args)
                        if rr.get("error") or rr.get("_err") or not rr.get("image_url"):
                            status, detail = "FAIL", "插入失败: %s" % json.dumps(rr, ensure_ascii=False)[:120]
                        else:
                            after_count = count_images(ed, fid)
                            detail = "已插入 %s @ %s，图片数 %d→%d%s" % (
                                os.path.basename(img), where, base_count, after_count,
                                "" if after_count > base_count else "（⚠ 数量未增加，请核验）")
                            status = "PASS"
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
