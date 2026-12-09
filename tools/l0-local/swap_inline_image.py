# -*- coding: utf-8 -*-
"""
swap_inline_image.py — docx 内置图片"换图"：只换字节，不动版式

用途：往来函/证明册/业绩材料里常有一张"凭证图"（汇款回单、验票截图、发票截图），
换项目时只需换这张图。手工删图再插图有四个坑：
  ① inline 段落一删，后面所有段落上移，**浮动红章（wp:anchor，positionV 相对段落）
     跟着自己的锚点段走**，落款与章的相对关系被打乱；
  ② 重新插图会按图片原始像素落一个"默认尺寸"，和原来满版宽不一致，右缘参差；
  ③ 新图长宽比和旧图不同，沿用旧 extent 会把图压扁/拉长（回单尤其明显）；
  ④ 图片部件换了格式（png↔jpeg）但 content type 没换，Word 报"图片无法显示"。

本脚本只做一件事：**定位那张 inline 图 → 换部件字节 → 按新图长宽比重算 cy**，
并回读断言浮动红章的 extent/posV/posH 一个字节没变。

用法：
  python swap_inline_image.py --doc 往来函.docx --image 新回单.png --out 往来函_新.docx
  python swap_inline_image.py --doc X.docx --image Y.png --after-text "汇款凭证" --dry-run

退出码：0=成功；2=失败（找不到槽位/图片损坏/红章几何变化）
"""
import argparse
import io
import json
import os
import shutil
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

import docx
from docx.oxml.ns import qn
from PIL import Image

EMU_PER_PT = 12700
EXT2PIL = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".bmp": "BMP", ".gif": "GIF", ".tif": "TIFF", ".tiff": "TIFF"}
PIL2CT = {"PNG": "image/png", "JPEG": "image/jpeg", "BMP": "image/bmp", "GIF": "image/gif", "TIFF": "image/tiff"}


def report(**kw):
    print("REPORT_JSON " + json.dumps(kw, ensure_ascii=False))


def seal_geometry(doc):
    """浮动图（wp:anchor）的 extent/posV/posH —— 红章不许动"""
    out = []
    for p in doc.paragraphs:
        for a in p._element.findall(".//" + qn("wp:anchor")):
            e, v, h = a.find(qn("wp:extent")), a.find(".//" + qn("wp:positionV") + "/" + qn("wp:posOffset")), a.find(".//" + qn("wp:positionH") + "/" + qn("wp:posOffset"))
            out.append((int(e.get("cx")), int(e.get("cy")),
                        int(v.text) if v is not None else None,
                        int(h.text) if h is not None else None))
    return out


def inline_slots(doc):
    """返回 [(段落序号, 段落, drawing元素, rId)] —— 只取 inline（非浮动）图"""
    slots = []
    for i, p in enumerate(doc.paragraphs):
        for el in p._element.findall(".//" + qn("w:drawing")):
            if el.find(qn("wp:anchor")) is not None:
                continue
            blip = el.find(".//" + qn("a:blip"))
            rid = blip.get(qn("r:embed")) if blip is not None else None
            slots.append((i, p, el, rid))
    return slots


def para_texts(doc):
    return [(i, (p.text or "").strip()) for i, p in enumerate(doc.paragraphs)]


def pick_slot(doc, slots, slot_no, after_text):
    if after_text:
        texts = para_texts(doc)
        for idx, p, el, rid in slots:
            for j in range(idx - 1, -1, -1):
                t = texts[j][1]
                if not t:
                    continue
                if after_text in t:
                    return idx, p, el, rid, "after_text:" + t[:30]
                break  # 只看紧邻的上一个非空段
        raise SystemExit("没找到紧邻「%s」的 inline 图" % after_text)
    if not slots:
        raise SystemExit("文档里没有 inline 图")
    if slot_no < 1 or slot_no > len(slots):
        raise SystemExit("槽位号越界：文档共 %d 个 inline 图" % len(slots))
    idx, p, el, rid = slots[slot_no - 1]
    return idx, p, el, rid, "slot#%d" % slot_no


def convert_to(binding, target_fmt, quality=92):
    """把新图转成旧部件同格式（避免 content-type 与 partname 不一致）"""
    im = Image.open(binding)
    im.load()
    if target_fmt == "JPEG":
        if im.mode not in ("RGB", "L"):
            im = im.convert("RGB")
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=quality, optimize=True)
        return buf.getvalue()
    if target_fmt == "PNG":
        buf = io.BytesIO()
        im.save(buf, format="PNG", optimize=True)
        return buf.getvalue()
    buf = io.BytesIO()
    im.save(buf, format=target_fmt)
    return buf.getvalue()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--image", required=True)
    ap.add_argument("--out", default="")
    ap.add_argument("--slot", type=int, default=1, help="第几个 inline 图（1 起）")
    ap.add_argument("--after-text", default="", help="按紧邻上文定位，如 '汇款凭证'")
    ap.add_argument("--width-emu", type=int, default=0, help="指定显示宽度EMU，0=沿用旧值")
    ap.add_argument("--no-keep-aspect", action="store_true", help="不按新图长宽比重算高度（会变形）")
    ap.add_argument("--quality", type=int, default=92)
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    if not os.path.isfile(a.doc):
        report(ok=False, error="doc 不存在: " + a.doc); sys.exit(2)
    if not os.path.isfile(a.image):
        report(ok=False, error="image 不存在: " + a.image); sys.exit(2)

    doc = docx.Document(a.doc)
    seal_before = seal_geometry(doc)
    slots = inline_slots(doc)
    idx, p, el, rid, how = pick_slot(doc, slots, a.slot, a.after_text)

    if not rid or rid not in doc.part.rels:
        report(ok=False, error="该 inline 图没有有效 rId"); sys.exit(2)
    part = doc.part.rels[rid].target_part
    partname = str(part.partname)
    old_ext = os.path.splitext(partname)[1].lower()
    old_blob = part.blob
    target_fmt = EXT2PIL.get(old_ext, "PNG")

    new_blob = convert_to(a.image, target_fmt, a.quality) if not a.dry_run else open(a.image, "rb").read()
    w, h = Image.open(io.BytesIO(new_blob)).size

    ext = el.find(".//" + qn("wp:extent"))
    if ext is None:
        report(ok=False, error="graphic 里没有 wp:extent，结构异常"); sys.exit(2)
    old_cx, old_cy = int(ext.get("cx")), int(ext.get("cy"))
    cx = a.width_emu or old_cx
    cy = old_cy if a.no_keep_aspect else round(cx * h / w)

    info = {
        "doc": a.doc, "slot": how, "para_index": idx, "part": partname,
        "old": {"cx": old_cx, "cy": old_cy, "bytes": len(old_blob), "ext": old_ext},
        "new": {"cx": cx, "cy": cy, "bytes": len(new_blob), "px": [w, h],
                "pt": [round(cx / EMU_PER_PT, 1), round(cy / EMU_PER_PT, 1)]},
        "seal": seal_before,
    }

    if a.dry_run:
        report(ok=True, dry_run=True, **info); return

    part._blob = new_blob
    ext.set("cx", str(cx)); ext.set("cy", str(cy))
    for ae in el.iter(qn("a:ext")):
        ae.set("cx", str(cx)); ae.set("cy", str(cy))

    out = a.out or os.path.splitext(a.doc)[0] + "_换图" + os.path.splitext(a.doc)[1]
    doc.save(out)

    d2 = docx.Document(out)
    seal_after = seal_geometry(d2)
    ok = seal_after == seal_before
    # 回读：确认槽位仍是 inline 图且尺寸已生效
    slots2 = inline_slots(d2)
    back = None
    if slots2:
        s = slots2[min(idx, len(slots2) - 1)][2]
        e2 = s.find(".//" + qn("wp:extent"))
        back = (int(e2.get("cx")), int(e2.get("cy")))
    info.update({"saved": out, "seal_after": seal_after, "seal_unchanged": ok, "extent_readback": back})
    print("换图完成：%s  (%s)  %.1f×%.1f pt" % (os.path.basename(out), partname, cx / EMU_PER_PT, cy / EMU_PER_PT))
    print("红章几何：%s → %s  %s" % (seal_before, seal_after, "未变 ✓" if ok else "已变 ✗"))
    report(ok=ok, **info)
    sys.exit(0 if ok else 2)


if __name__ == "__main__":
    main()
