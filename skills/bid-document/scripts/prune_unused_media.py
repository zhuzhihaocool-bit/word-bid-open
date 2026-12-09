# -*- coding: utf-8 -*-
"""prune_unused_media.py — 剔除 docx 里"已删段但图片还在"的孤儿媒体，给文档瘦身

对应 references/library-qualification-book.md §四。

为什么需要它（2026-12 水务入库实测）：
  python-docx **删段落不删 media**。删掉 300 段（含 144 张证书图）后，
  `word/media/` 里那 144 张图原封不动躺着，relationships 也还在，
  文件从 97MB 涨到 197MB —— 而 Word 里根本看不到它们。

  更隐蔽的：反复"搬入→删掉→再搬入"的循环里，每一轮的图都沉淀在包里，
  最终体积 = 所有历史轮次之和，而不是当前可见内容。

做法：
  1) 扫所有 .xml（document / header / footer / footnotes / endnotes），
     收集被 `r:embed` / `r:id` / `r:link` 引用到的 rId 集合
  2) 读 word/_rels/document.xml.rels，把 Type 以 /image 结尾且 rId 未被引用的
     Relationship 删掉，同时删掉对应的 word/media/xxx 文件
  3) 重打包（保留原 ZipInfo，不动压缩方式，避免破坏 docProps 顺序）
  4) **必跑** docx_integrity 验证（R3 图片缺失 / R1 悬空关系）

安全边界：
  - 只删 Type 为 /image 的孤儿关系；页眉页脚/超链接/自定义属性一律不碰
  - 有 --keep 名单时，命中名单的媒体即使"未引用"也保留（人工确认过要留的）
  - 默认先 --report 看会删多少，再实跑

用法：
  python prune_unused_media.py --doc X.docx --report
  python prune_unused_media.py --doc X.docx
  python prune_unused_media.py --doc X.docx --keep image12.jpg,image35.jpg
"""
import argparse
import os
import re
import shutil
import sys
import zipfile

REL_RE = re.compile(r'<Relationship\b[^>]*/>')
ATTR_ID = re.compile(r'Id="([^"]+)"')
ATTR_TYPE = re.compile(r'Type="([^"]+)"')
ATTR_TARGET = re.compile(r'Target="([^"]+)"')
REF_RE = re.compile(r'r:(?:embed|id|link)="(rId\d+)"')


def scan_used(z):
    used = set()
    for n in z.namelist():
        if not n.endswith(".xml"):
            continue
        try:
            x = z.read(n).decode("utf8", "ignore")
        except Exception:
            continue
        used |= set(REF_RE.findall(x))
    return used


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--report", action="store_true", help="只报告不写盘")
    ap.add_argument("--keep", default="", help="逗号分隔的媒体文件名，强制保留")
    ap.add_argument("--out", default="", help="另存路径（缺省就地改）")
    args = ap.parse_args()

    keep = {k.strip() for k in args.keep.split(",") if k.strip()}
    src = args.doc
    size0 = os.path.getsize(src)

    z = zipfile.ZipFile(src)
    used = scan_used(z)

    rels_name = "word/_rels/document.xml.rels"
    if rels_name not in z.namelist():
        print("[FAIL] 找不到 word/_rels/document.xml.rels")
        return 2
    rels = z.read(rels_name).decode("utf8")

    drop_rel, drop_part = [], []
    for m in REL_RE.finditer(rels):
        s = m.group(0)
        rid = ATTR_ID.search(s).group(1)
        typ = ATTR_TYPE.search(s).group(1)
        tgt = ATTR_TARGET.search(s).group(1)
        if not typ.endswith("/image"):
            continue
        if rid in used:
            continue
        name = "word/" + tgt.lstrip("/").replace("word/", "", 1)
        if os.path.basename(name) in keep:
            continue
        drop_rel.append(s)
        drop_part.append(name)

    new_rels = rels
    for s in drop_rel:
        new_rels = new_rels.replace(s, "")

    # 未被任何关系引用的 media（彻底孤儿文件）
    referenced = set()
    for m in REL_RE.finditer(new_rels):
        s = m.group(0)
        typ = ATTR_TYPE.search(s).group(1)
        tgt = ATTR_TARGET.search(s).group(1)
        if typ.endswith("/image"):
            referenced.add("word/" + tgt.lstrip("/").replace("word/", "", 1))
    all_media = [n for n in z.namelist()
                 if n.startswith("word/media/") and n not in referenced
                 and os.path.basename(n) not in keep]
    drop_part = sorted(set(drop_part) | set(all_media))

    saved = 0
    for p in drop_part:
        try:
            saved += z.getinfo(p).file_size
        except KeyError:
            pass

    print(f"[体积] {size0 / 1048576:.1f} MB")
    print(f"[关系] 删除孤儿 image 关系 {len(drop_rel)} 条")
    print(f"[媒体] 删除未引用媒体 {len(drop_part)} 个，约省 {saved / 1048576:.1f} MB")
    if drop_part[:5]:
        print("       例：" + ", ".join(os.path.basename(p) for p in drop_part[:5]))

    if args.report:
        print("[dry-run] 未写盘。去掉 --report 实跑。")
        z.close()
        return 0

    tmp = src + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for it in z.infolist():
            if it.filename in drop_part:
                continue
            data = z.read(it.filename)
            if it.filename == rels_name:
                data = new_rels.encode("utf8")
            out.writestr(it, data)
    z.close()

    dst = args.out or src
    if args.out and os.path.abspath(args.out) != os.path.abspath(src):
        shutil.copyfile(tmp, args.out)
        os.remove(tmp)
    else:
        os.replace(tmp, src)
    size1 = os.path.getsize(dst)
    print(f"[done] {size1 / 1048576:.1f} MB（-{(size0 - size1) / 1048576:.1f} MB）")
    print("[必做] 接着跑 word-bid:docx_integrity 验证 R3 图片缺失 / R1 悬空关系")
    return 0


if __name__ == "__main__":
    sys.exit(main())
