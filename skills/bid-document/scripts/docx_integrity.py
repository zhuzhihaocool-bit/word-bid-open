# -*- coding: utf-8 -*-
"""
docx_integrity.py — docx "能不能被 Word 打开"的结构体检（纯读 XML，不开 Word）

背景（2026-12 实测，一次真实的"文件已损坏"事故）：
  给文档插分节符时 deepcopy 了文档级 sectPr，连带复制了 <w:footerReference r:id="rId141"/>；
  之后为了让目录"无页码"而取消页脚链接，python-docx 删掉了 rels 里的 footer 关系，
  但复制出来的 sectPr 仍引用同一个 rId → 悬空引用 → Word 报"文件可能已经损坏"。

恶性之处：python-docx 能读、zip 完整、document.xml 能解析、validate_doc 报 FAIL=0，
所有现有检查都过，只有 Word 打不开。

本工具专查这类"Word 视角"的结构问题：
  R1 悬空关系   document.xml 引用 /footer*.xml /header*.xml 等 rId，但 rels 里没有定义
  R2 孤儿分节   sectPr 里 headerReference/footerReference 指向的 part 实际不存在
  R3 引用越界   drawing 的 r:embed 指向的图片 part 不存在
  R4 书签失衡   bookmarkStart 与 bookmarkEnd 的 w:id 不成对
  R5 docPr 重号 wp:docPr/@id 重复（Word 容忍但导出可能错图）
  R6 分节无页脚 某一节既无自己的 footerReference 也未继承（整节无页码，多为误操作）
  R7 XML 损坏   各 part XML 无法解析

用法:
  python docx_integrity.py --doc <docx> [--json <out.json>] [--fix-orphan-refs]

  --fix-orphan-refs  删除 sectPr 中指向不存在 part 的 headerReference/footerReference
                     （这是把"打不开"救回"能打开"的关键一步，改前自动备份 .bak_integrity）

退出码: 0=全部通过；1=发现问题（已列出）；2=参数或读文件失败
"""
import os
import re
import sys
import json
import shutil
import zipfile
import argparse

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def parse_xml(data, name, issues):
    try:
        from lxml import etree
    except ImportError:
        return None
    try:
        return etree.fromstring(data)
    except Exception as e:
        issues.append({
            "rule": "R7", "level": "FAIL",
            "part": name, "detail": "XML 解析失败: %s" % str(e)[:120],
        })
        return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True)
    ap.add_argument("--json", default="")
    ap.add_argument("--fix-orphan-refs", action="store_true")
    a = ap.parse_args()

    path = os.path.abspath(a.doc)
    if not os.path.exists(path):
        print("FAIL 文件不存在: %s" % path)
        return 2

    issues = []
    z = zipfile.ZipFile(path)
    names = set(z.namelist())

    # ---------- 关系表 ----------
    rels_path = "word/_rels/document.xml.rels"
    if rels_path not in names:
        print("FAIL 缺少 %s" % rels_path)
        return 2
    rels_root = parse_xml(z.read(rels_path), rels_path, issues)
    rels = {}
    if rels_root is not None:
        for r in rels_root:
            rid = r.get("Id")
            tgt = r.get("Target", "")
            rtype = r.get("Type", "")
            rels[rid] = {"target": tgt, "type": rtype}

    def resolve(tgt):
        """把 rels 的 Target 解析成 zip 内路径"""
        t = tgt.lstrip("/")
        if t.startswith("word/"):
            return t
        return "word/" + t

    # ---------- 正文 ----------
    doc_root = parse_xml(z.read("word/document.xml"), "word/document.xml", issues)
    if doc_root is None:
        emit(issues, a.json)
        return 1

    # R3: drawing 引用
    missing_embed = {}
    for el in doc_root.iter():
        for k, v in el.attrib.items():
            if k == "{%s}embed" % R or (k.endswith("}link") and v.startswith("rId")):
                if v not in rels:
                    missing_embed.setdefault(v, 0)
                    missing_embed[v] += 1
    for rid, cnt in missing_embed.items():
        issues.append({
            "rule": "R3", "level": "FAIL", "ref": rid,
            "detail": "图片/嵌入对象引用 %s 未在 rels 中定义（%d 处），Word 会报损坏" % (rid, cnt),
        })

    # R1/R2: sectPr 里的 header/footer 引用
    ref_tags = ("{%s}headerReference" % W, "{%s}footerReference" % W)
    bad_refs = []
    orphan_refs = []
    sect_no = 0
    for sect in doc_root.iter("{%s}sectPr" % W):
        sect_no += 1
        has_footer = False
        for ref in sect:
            if ref.tag in ref_tags:
                has_footer = True
                rid = ref.get("{%s}id" % R)
                if rid not in rels:
                    bad_refs.append((sect_no, ref.tag.split("}")[1], rid))
                else:
                    part = resolve(rels[rid]["target"])
                    if part not in names:
                        orphan_refs.append((sect_no, ref.tag.split("}")[1], rid, part))
        if not has_footer and sect_no > 0:
            issues.append({
                "rule": "R6", "level": "WARN", "section": sect_no,
                "detail": "本节无任何 header/footer 引用（若为封面/目录属正常，正文节则页码会缺失）",
            })

    for sect_no, tag, rid in bad_refs:
        issues.append({
            "rule": "R1", "level": "FAIL", "section": sect_no, "ref": rid,
            "detail": "第 %d 节的 %s 引用 %s 未在 rels 中定义 → 悬空引用 → Word 报「文件可能已经损坏」"
                      % (sect_no, tag, rid),
            "fixable": True,
        })
    for sect_no, tag, rid, part in orphan_refs:
        issues.append({
            "rule": "R2", "level": "FAIL", "section": sect_no, "ref": rid,
            "detail": "第 %d 节的 %s 指向 %s，但该 part 在 zip 中不存在" % (sect_no, tag, part),
            "fixable": True,
        })

    # R4: 书签平衡
    from collections import Counter
    bs = Counter(e.get("{%s}id" % W) for e in doc_root.iter("{%s}bookmarkStart" % W))
    be = Counter(e.get("{%s}id" % W) for e in doc_root.iter("{%s}bookmarkEnd" % W))
    for bid in set(bs) | set(be):
        if bs.get(bid, 0) != be.get(bid, 0):
            issues.append({
                "rule": "R4", "level": "FAIL", "id": bid,
                "detail": "书签 id=%s 起止不平衡（start %d / end %d），交叉引用会显示「错误!未定义书签」"
                          % (bid, bs.get(bid, 0), be.get(bid, 0)),
            })

    # R5: docPr id 重复
    ids = [e.get("id") for e in doc_root.iter(
        "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr")]
    dup = [k for k, v in Counter(ids).items() if v > 1]
    if dup:
        issues.append({
            "rule": "R5", "level": "WARN",
            "detail": "wp:docPr id 重复 %d 个（如 %s），Word 能开但导出可能错图"
                      % (len(dup), dup[:5]),
        })

    # ---------- 修复 ----------
    fixed = 0
    if a.fix_orphan_refs and (bad_refs or orphan_refs):
        bad_rids = {rid for _, _, rid in bad_refs} | {rid for _, _, rid, _ in orphan_refs}
        for sect in doc_root.iter("{%s}sectPr" % W):
            for ref in list(sect):
                if ref.tag in ref_tags and ref.get("{%s}id" % R) in bad_rids:
                    sect.remove(ref)
                    fixed += 1
        if fixed:
            bak = path + ".bak_integrity"
            shutil.copy(path, bak)
            from lxml import etree
            newdoc = etree.tostring(doc_root, xml_declaration=True,
                                    encoding="UTF-8", standalone=True)
            tmp = path + ".tmp_fix"
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
                for item in z.infolist():
                    if item.filename == "word/document.xml":
                        out.writestr(item, newdoc)
                    else:
                        out.writestr(item, z.read(item.filename))
            z.close()
            os.replace(tmp, path)
            print("已移除 %d 处悬空 header/footer 引用，备份: %s" % (fixed, bak))

    # ---------- 输出 ----------
    if not issues:
        print("=== docx 结构体检 ===")
        print("文件: %s" % path)
        print("[PASS] 无悬空关系 / 书签平衡 / 关系引用完整")
        print("分节数: %d" % sect_no)
        print("结论: 通过")
        emit([], a.json, path, sect_no)
        return 0

    print("=== docx 结构体检 ===")
    print("文件: %s" % path)
    print("分节数: %d" % sect_no)
    fail = [i for i in issues if i["level"] == "FAIL"]
    warn = [i for i in issues if i["level"] == "WARN"]
    for i in issues:
        print("[%s] %s %s" % (i["level"], i["rule"], i["detail"]))
    print("--- 合计: FAIL %d / WARN %d" % (len(fail), len(warn)))
    if fail:
        print("=== 结论: 不通过（Word 可能打不开，加 --fix-orphan-refs 尝试修复 R1/R2）===")
    emit(issues, a.json, path, sect_no)
    return 1


def emit(issues, json_out, path=None, sect=0):
    rec = {
        "doc": path or "",
        "pass": len([i for i in issues if i.get("level") == "FAIL"]) == 0,
        "sections": sect,
        "issues": issues,
    }
    line = json.dumps(rec, ensure_ascii=False)
    print("REPORT_JSON: " + line)
    if json_out:
        with open(json_out, "w", encoding="utf-8") as f:
            f.write(line)


if __name__ == "__main__":
    sys.exit(main())
