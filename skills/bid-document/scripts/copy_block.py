#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
copy_block.py —— 跨 docx 整块复制（保留原生表格/图片/合并单元格）

解决的三大坑（实测踩过，缺任一即 Word 报"文件已损坏"）：
  1. PAGEREF 域  —— 源文档目录域的 instrText 指向源 TOC 书签，目标文档无该书签 → 损坏
  2. 超链接 rId  —— w:hyperlink r:id 指向源文档的外部关系，目标文档无此关系 → 损坏
  3. 图片重名+docPr重复 —— python-docx 的 relate_to 会复用已有 media 文件名，
                         且 deepcopy 带入源 docPr id 造成重复 → Word 拒绝打开

做法：
  · 域（fldChar/instrText 所在 run）整 run 删除
  · 超链接解包为普通 run（保留文字，去掉 r:id/anchor）
  · 图片按唯一文件名 wc{n}.{ext} 新建 part，重新 relate_to 得到新 rId
  · 去掉 w14:paraId/textId；全文 docPr id 重编号保证唯一

用法：
  # 1) 先摸底：看源文档结构，找到要复制的区间
  python copy_block.py --src 源.docx --list

  # 2) 按标题区间复制（Heading 1「机构执业资格证书」→ 下一个 Heading 1）
  python copy_block.py --src 源.docx --dst 目标.docx \
      --h1 "机构执业资格证书" --after-h2 "价格鉴证评估机构职业登记证书"

  # 3) 按关键词复制某个 H2 小节
  python copy_block.py --src 源.docx --dst 目标.docx --h2 "内部控制制度"

  # 4) 按段落区间复制
  python copy_block.py --src 源.docx --dst 目标.docx --range 90-94

  # 5) 干跑：只看会复制什么，不写盘
  python copy_block.py --src 源.docx --dst 目标.docx --h1 "机构执业资格证书" --dry-run
"""
import argparse
import copy
import io
import json
import os
import re
import sys
import zipfile
from collections import Counter

import docx
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
IMG_REL = ("http://schemas.openxmlformats.org/officeDocument/2006/"
           "relationships/image")


# ---------------------------------------------------------------- 结构解析
def load_items(path):
    """按 body 顺序返回 [(kind, obj)]，kind ∈ {p, t, s}"""
    d = docx.Document(path)
    items = []
    for ch in d.element.body.iterchildren():
        if ch.tag.endswith("}p"):
            items.append(("p", Paragraph(ch, d)))
        elif ch.tag.endswith("}tbl"):
            items.append(("t", Table(ch, d)))
        elif ch.tag.endswith("}sectPr"):
            items.append(("s", ch))
    return d, items


def list_structure(items):
    out = []
    for i, (k, v) in enumerate(items):
        if k == "s":
            continue
        if k == "t":
            out.append({"idx": i, "kind": "table",
                        "rows": len(v.rows), "cols": len(v.columns),
                        "text": " ".join(c.text.strip() for r in v.rows for c in r.cells)[:70]})
            continue
        xml = v._element.xml
        out.append({
            "idx": i,
            "kind": "para",
            "style": v.style.name,
            "imgs": xml.count("<a:blip"),
            "text": v.text.strip()[:70],
        })
    return out


# ---------------------------------------------------------------- 修复三坑
def strip_fields(el):
    """删除域：含 fldChar / instrText 的 run 整 run 移除（第 1 坑）"""
    n = 0
    for r in list(el.iter(qn("w:r"))):
        if r.find(qn("w:fldChar")) is not None or r.find(qn("w:instrText")) is not None:
            r.getparent().remove(r)
            n += 1
    return n


def unwrap_hyperlinks(el):
    """解包 w:hyperlink 为普通 run，去掉外部 r:id 引用（第 2 坑）"""
    n = 0
    for h in list(el.iter(qn("w:hyperlink"))):
        parent = h.getparent()
        idx = list(parent).index(h)
        for child in list(h):
            h.remove(child)
            parent.insert(idx, child)
            idx += 1
        parent.remove(h)
        n += 1
    return n


def strip_unique_ids(el):
    """去掉源文档 w14:paraId / textId，避免与目标冲突"""
    for tag in ("{%s}paraId" % W14, "{%s}textId" % W14):
        for node in el.iter():
            node.attrib.pop(tag, None)


def clone_image(sd, td, old_rid):
    """
    把源图片字节挂到目标文档，返回新 rId。

    关键：必须走 StoryPart.get_or_add_image()（内部 = package.image_parts
    + relate_to），它会把 ImagePart 真正注册进 package 的 rels 图。
    直接 Part(...) + pkg.parts.append() 是**无效**的——OpcPackage.parts
    是只读 property（对 rels 图做深度遍历），append 不报错但 part 不会落盘，
    结果是 rels 指向不存在的 media 文件 → Word 报"文件损坏"。
    """
    try:
        sp = sd.part.related_parts[old_rid]
    except KeyError:
        return None
    blob = sp.blob
    try:
        rid, _img = td.part.get_or_add_image(io.BytesIO(blob))
        return rid
    except Exception:
        return None


def remap_images(sd, td, el):
    n = 0
    rid_attr = qn("r:embed")
    for blip in el.iter("{%s}blip" % A):
        old = blip.get(rid_attr)
        if not old:
            continue
        new = clone_image(sd, td, old)
        if new:
            blip.set(rid_attr, new)
            n += 1
    # VML 旧式图
    rid2 = qn("r:id")
    for im in el.iter("{urn:schemas-microsoft-com:vml}imagedata"):
        old = im.get(rid2)
        if not old:
            continue
        new = clone_image(sd, td, old)
        if new:
            im.set(rid2, new)
            n += 1
    return n


def renumber_docpr(doc, scope=None):
    """
    给 docPr id 连续重编号（Word 要求全局唯一）。

    ⚠️ 只处理 scope 内的元素。传 None 时遍历整个 body —— **危险**：
    会给原文档的图全部换 id，破坏 Word 与已有 bookmark/节引用的关联，
    实测直接导致文件打不开。新增块插入后应传新增块的元素列表。
    """
    root = scope if scope is not None else doc.element.body
    # 全局已用 id（保持原有 id 不动，只给新增的找空位）
    used = set()
    for dp in doc.element.body.iter(
            "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):
        try:
            used.add(int(dp.get("id")))
        except (TypeError, ValueError):
            pass
    n = 0
    nxt = (max(used) + 1) if used else 1001
    for el in root:
        for dp in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):
            # 只改落在本次新增块里的 docPr
            dp.set("id", str(nxt))
            nxt += 1
            n += 1
    return n


def fix_anchors_to_inline(doc, scope=None):
    """
    浮动图 wp:anchor → wp:inline。

    ⚠️ 同样只处理 scope 内元素，避免动到原文档的浮动图
    （页眉 LOGO、红章等浮动图一旦变成内联会打乱版面甚至损坏文档）。
    """
    WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    root = scope if scope is not None else [doc.element.body]
    n = 0
    for el in root:
        for anchor in list(el.iter("{%s}anchor" % WP)):
            parent = anchor.getparent()
            inline = parent.makeelement("{%s}inline" % WP, {})
            for tag in ("extent", "effectExtent", "docPr", "cNvGraphicFramePr", "graphic"):
                e = anchor.find("{%s}%s" % (WP, tag))
                if e is not None:
                    inline.append(copy.deepcopy(e))
            for a in ("distT", "distB", "distL", "distR"):
                v = anchor.get(a)
                if v is not None:
                    inline.set(a, v)
            idx = list(parent).index(anchor)
            parent.remove(anchor)
            parent.insert(idx, inline)
            n += 1
    return n


# ---------------------------------------------------------------- 区间定位
def find_heading(items, level, keyword, start=0):
    style = "Heading %d" % level
    for i in range(start, len(items)):
        k, v = items[i]
        if k == "p" and v.style.name == style and keyword in v.text:
            return i
    return None


def next_heading(items, i, max_level=1):
    """i 之后第一个层级 <= max_level 的标题索引"""
    want = {"Heading %d" % L for L in range(1, max_level + 1)}
    for j in range(i + 1, len(items)):
        k, v = items[j]
        if k == "p" and v.style.name in want:
            return j
    return len(items)


def resolve_range(items, args):
    """返回 (start, end) 半开区间"""
    if args.range:
        a, b = args.range.split("-")
        return int(a), int(b) + 1
    if args.h1:
        a = find_heading(items, 1, args.h1)
        if a is None:
            raise SystemExit("未找到 Heading 1: " + args.h1)
        b = next_heading(items, a, max_level=1)
        return a + 1, b          # 跳过 H1 自身，保留其下所有 H2 与图片
    if args.h2:
        a = find_heading(items, 2, args.h2)
        if a is None:
            raise SystemExit("未找到 Heading 2: " + args.h2)
        b = next_heading(items, a, max_level=2)
        return a, b              # 含 H2 自身
    if args.h3:
        a = find_heading(items, 3, args.h3)
        if a is None:
            raise SystemExit("未找到 Heading 3: " + args.h3)
        b = next_heading(items, a, max_level=3)
        return a, b
    raise SystemExit("须指定 --h1 / --h2 / --h3 / --range 之一")


def find_anchor(doc, args):
    """目标文档中的插入锚点"""
    for p in doc.paragraphs:
        if args.after_h2 and p.style.name == "Heading 2" and args.after_h2 in p.text:
            # 取该 H2 小节的最后一块
            kids = list(doc.element.body.iterchildren())
            i0 = kids.index(p._element)
            last = p._element
            for i in range(i0 + 1, len(kids)):
                e = kids[i]
                if e.tag.endswith("}p"):
                    pp = Paragraph(e, doc)
                    if pp.style.name in ("Heading 1", "Heading 2"):
                        break
                if e.tag.endswith("}sectPr"):
                    continue
                last = e
            return last
        if args.after_h1 and p.style.name == "Heading 1" and args.after_h1 in p.text:
            return p._element
    raise SystemExit("未找到目标锚点: after_h2=%r after_h1=%r"
                     % (args.after_h2, args.after_h1))


# ---------------------------------------------------------------- 主流程
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src")
    ap.add_argument("--dst")
    ap.add_argument("--list", action="store_true", help="列源文档结构")
    ap.add_argument("--h1")
    ap.add_argument("--h2")
    ap.add_argument("--h3")
    ap.add_argument("--range", dest="range")
    ap.add_argument("--after-h2", dest="after_h2", help="插到目标该 H2 小节末尾")
    ap.add_argument("--after-h1", dest="after_h1", help="插到目标该 H1 标题之后")
    ap.add_argument("--out", help="另存为新文件（缺省就地改 dst）")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    if not args.src:
        raise SystemExit("须指定 --src")

    if args.list:
        _, items = load_items(args.src)
        info = list_structure(items)
        print(json.dumps({"ok": True, "total": len(info), "structure": info},
                         ensure_ascii=False, indent=1))
        return

    if not args.dst:
        raise SystemExit("须指定 --dst")

    sd, sitems = load_items(args.src)
    a, b = resolve_range(sitems, args)
    print("源区间 [%d, %d) 共 %d 块" % (a, b, b - a))

    if args.dry_run:
        preview = []
        for j in range(a, b):
            k, v = sitems[j]
            if k == "s":
                continue
            if k == "t":
                preview.append({"idx": j, "kind": "table",
                                "rows": len(v.rows), "cols": len(v.columns)})
            else:
                preview.append({"idx": j, "kind": "para",
                                "style": v.style.name,
                                "imgs": v._element.xml.count("<a:blip"),
                                "text": v.text.strip()[:60]})
        print(json.dumps({"ok": True, "dry_run": True, "range": [a, b],
                          "blocks": preview}, ensure_ascii=False, indent=1))
        return

    td = docx.Document(args.dst)
    anchor = find_anchor(td, args)

    cur = anchor
    stats = {"blocks": 0, "images": 0, "fields_removed": 0,
             "hyperlinks_unwrapped": 0, "anchors_fixed": 0, "docpr_renumbered": 0}
    added = []          # 本次新增的元素，后处理只在这个范围内动

    for j in range(a, b):
        k, v = sitems[j]
        if k == "s":
            continue
        new_el = copy.deepcopy(v._element)
        stats["fields_removed"] += strip_fields(new_el)
        stats["hyperlinks_unwrapped"] += unwrap_hyperlinks(new_el)
        strip_unique_ids(new_el)
        stats["images"] += remap_images(sd, td, new_el)
        cur.addnext(new_el)
        cur = new_el
        added.append(new_el)
        stats["blocks"] += 1

    # 只在新增块范围内做后处理（碰原文档 = 破坏 Word 结构）
    if added:
        stats["anchors_fixed"] = fix_anchors_to_inline(td, scope=added)
        stats["docpr_renumbered"] = renumber_docpr(td, scope=added)

    out = args.out or args.dst
    td.save(out)

    # 完整性自检
    warn = []
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        dup = [x for x, c in Counter(names).items() if c > 1]
        if dup:
            warn.append("zip 内重复条目: %s" % dup[:5])
        xml = z.read("word/document.xml").decode("utf-8")
        # 只警告「新增块里残留锚点」；原文档自带的浮动图（页眉 LOGO、红章）不动它
        if "<wp:anchor" in xml:
            warn.append("文档含浮动图 wp:anchor %d 处（若为原有页眉/红章属正常，"
                        "请确认新增块内无 anchor）" % xml.count("<wp:anchor"))
        # PAGEREF 本身不是问题——目标文档自带目录也会有。
        # 真正致命的是「引用了不存在的书签」，只查这一条。
        refs = set(re.findall(r"PAGEREF (\S+?)[ \\]", xml))
        bms = set(re.findall(r'w:bookmarkStart[^>]*w:name="([^"]+)"', xml))
        dangling = sorted(r for r in refs if r not in bms)
        if dangling:
            warn.append("PAGEREF 指向不存在的书签 %d 个: %s"
                        % (len(dangling), dangling[:5]))

    result = {"ok": not warn, "out": out, "range": [a, b],
              "anchor": str(anchor.tag), "stats": stats, "warnings": warn}
    print(json.dumps(result, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
