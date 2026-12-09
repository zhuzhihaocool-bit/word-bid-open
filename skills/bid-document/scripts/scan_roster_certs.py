#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从"名册类 docx"里按人提取内嵌证件图（学历/资格证/身份证/照片）。

为什么需要它（2026-11 教训）：
  公司很多 docx 是"一览表/登记卡册"形态——一张汇总表 + 每人一组"姓名段 + 证件图片段"。
  毕业证、学位证、资格证往往就内嵌在这些人名下面，**按文件名 Glob 永远搜不到**
  （文件名里没有"毕业证"字样，图片藏在 word/media/imageNNN.png）。
  实例：李四的纽约州立大学学位证 + 留服认证书，藏在
  「002-04-01 矿业权评估师一览表（2026-09-17共63人）.docx」第 229 段"李四"之后的 4 张图里。

判定规则：
  遍历 body 顶层元素，遇到"纯人名段落"（2~5 字、无图、无标点）即视为该人小节起点；
  其后连续的"无文字仅有图片"段落归入此人，直到下一个纯人名段落为止。

用法：
  # 列出某名册里每个人各有多少张图（先摸清结构）
  python scan_roster_certs.py --doc "名册.docx" --list

  # 提取指定人名的证件图
  python scan_roster_certs.py --doc "名册.docx" --names 李四 张三 --out "输出目录"

  # 不知道在哪本名册里，批量扫一个目录
  python scan_roster_certs.py --scan "D:/投标项目库" --names 李四 --out 输出目录

输出：<out>/<姓名>/<序号>_<原media名>.<ext>，并打印 JSON 摘要。
只读源 docx，不修改任何原件。
"""
import argparse
import io
import json
import os
import sys
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

# 证件图最小边长像素（过滤掉图标、印章小图、线条装饰）
MIN_SIDE = 220
# 视为"纯人名"的长度区间
NAME_MIN, NAME_MAX = 2, 5
BAN_CHARS = set("，。、：；（）()【】《》0123456789.%/")


def _is_person_name(text):
    """纯人名判定：2~5 字、全中文、不含标点数字。"""
    t = text.strip()
    if not (NAME_MIN <= len(t) <= NAME_MAX):
        return False
    if any(c in BAN_CHARS for c in t):
        return False
    return all("\u4e00" <= c <= "\u9fff" for c in t)


def iter_sections(doc_path):
    """产出 (姓名, [media相对路径...])，按人名小节切分。"""
    with zipfile.ZipFile(doc_path) as z:
        if "word/document.xml" not in z.namelist():
            return
        rels = {}
        try:
            for rel in ET.fromstring(z.read("word/_rels/document.xml.rels")):
                rels[rel.get("Id")] = rel.get("Target")
        except KeyError:
            return
        root = ET.fromstring(z.read("word/document.xml"))
        body = root.find(W + "body")
        if body is None:
            return

        cur_name, cur_imgs = None, []
        for el in body:
            if el.tag == W + "p":
                text = "".join(t.text or "" for t in el.iter(W + "t")).strip()
                blips = [rels.get(b.get(R + "embed")) for b in el.iter(A + "blip")]
                blips = [b for b in blips if b and b.startswith("media/")]
                if _is_person_name(text) and not blips:
                    if cur_name and cur_imgs:
                        yield cur_name, cur_imgs
                    cur_name, cur_imgs = text, []
                elif cur_name and blips:
                    cur_imgs.extend(blips)
            elif el.tag == W + "tbl":
                # 表格出现通常意味着上一人小节结束（汇总表/下一区块）
                if cur_name and cur_imgs:
                    yield cur_name, cur_imgs
                cur_name, cur_imgs = None, []
        if cur_name and cur_imgs:
            yield cur_name, cur_imgs


def extract(doc_path, names, out_dir, min_side=MIN_SIDE):
    """提取指定人名的证件图。返回 {姓名: [{"file":路径,"size":[w,h],"media":原图名}]}"""
    try:
        from PIL import Image
    except ImportError:
        Image = None

    wanted = set(names) if names else None
    result = {}
    try:
        sections = list(iter_sections(doc_path))
    except Exception as exc:  # noqa: BLE001
        return {"__error__": "%s: %s" % (type(exc).__name__, exc)}

    with zipfile.ZipFile(doc_path) as z:
        available = set(z.namelist())
        for name, imgs in sections:
            if wanted is not None and name not in wanted:
                continue
            picked = []
            for idx, media in enumerate(imgs, 1):
                member = "word/" + media
                if member not in available:
                    continue
                data = z.read(member)
                w = h = None
                if Image is not None:
                    try:
                        w, h = Image.open(io.BytesIO(data)).size
                        if min(w, h) < min_side:
                            continue  # 小图（图标/印章）跳过
                    except Exception:  # noqa: BLE001
                        pass
                if out_dir:
                    person_dir = os.path.join(out_dir, name)
                    os.makedirs(person_dir, exist_ok=True)
                    ext = os.path.splitext(media)[1] or ".bin"
                    fp = os.path.join(person_dir, "%02d_%s%s" % (idx, os.path.basename(media).split(".")[0], ext))
                    with open(fp, "wb") as fh:
                        fh.write(data)
                else:
                    fp = None
                picked.append({"file": fp, "size": [w, h] if w else None, "media": media})
            if picked:
                result[name] = picked
    return result


def main():
    ap = argparse.ArgumentParser(description="从名册类 docx 按人提取内嵌证件图")
    ap.add_argument("--doc", help="单个名册 docx")
    ap.add_argument("--scan", help="批量扫描目录（递归找 .docx）")
    ap.add_argument("--names", nargs="*", default=None, help="目标姓名（缺省=提取全部人）")
    ap.add_argument("--out", default="", help="输出目录（缺省只统计不落盘）")
    ap.add_argument("--list", action="store_true", help="只列出每人图片张数，不提取")
    ap.add_argument("--min-side", type=int, default=MIN_SIDE, help="证件图最小边长像素，默认 %d" % MIN_SIDE)
    ap.add_argument("--limit", type=int, default=0, help="扫描模式下最多检查多少个 docx（0=不限）")
    args = ap.parse_args()

    docs = []
    if args.doc:
        docs = [args.doc]
    elif args.scan:
        for root, dirs, files in os.walk(args.scan):
            dirs[:] = [d for d in dirs if d not in {".git", "node_modules", ".workbuddy", "__pycache__"}]
            for f in files:
                if f.lower().endswith(".docx") and not f.startswith("~$"):
                    docs.append(os.path.join(root, f))
        if args.limit:
            docs = docs[: args.limit]
    else:
        print("ERROR: 必须给 --doc 或 --scan", file=sys.stderr)
        sys.exit(1)

    summary = {"docs_checked": 0, "docs_with_hits": 0, "hits": {}}

    if args.list and args.doc:
        for name, imgs in iter_sections(args.doc):
            print("%-10s %d 张" % (name, len(imgs)))
        return

    for doc in docs:
        summary["docs_checked"] += 1
        got = extract(doc, args.names, "" if args.list else args.out, args.min_side)
        got.pop("__error__", None)
        if not got:
            continue
        # 扫描模式要求"命中目标姓名"，否则一本名册里几十人全会命中
        if args.names:
            got = {k: v for k, v in got.items() if k in set(args.names)}
            if not got:
                continue
        summary["docs_with_hits"] += 1
        for name, items in got.items():
            summary["hits"].setdefault(name, []).append(
                {"doc": doc, "count": len(items), "sizes": [i["size"] for i in items]}
            )

    if not args.list and args.out:
        # 落盘（每个 doc 单独提取一遍，避免 summary 里重复读）
        for doc in docs:
            extract(doc, args.names, args.out, args.min_side)

    print(json.dumps(summary, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
