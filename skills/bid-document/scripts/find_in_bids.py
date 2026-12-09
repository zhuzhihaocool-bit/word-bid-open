#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""find_in_bids.py — 跨历史投标文件全文检索定位（找合同页/业绩材料最快的一条路）

用途
----
某个业绩的合同页在底稿目录里找不到时，先别急着翻档案室：历史投标文件往往把
"合同 + 报告 + 备案表 + 专家审核意见 + 国企证明"整册装订进去了。本脚本一次扫描
一批历史标书（PDF/docx），按关键词定位到「哪个文件、第几页、命中什么」，再用
extract_pdf_pages 把页码范围抽成独立 PDF 直接复用。

典型用法
--------
1) 找合同页：
   python find_in_bids.py --roots "D:/投标/A项目" "D:/投标/B项目" \
          --keywords 浙江省三建 尚品商务楼

2) 只想知道某份标书里业绩是怎么组织的（业绩节结构）：
   python find_in_bids.py --roots "D:/投标/某项目/投标文件" \
          --keywords 一、合同复印件 二、项目评估报告 --structure

3) 顺带看 PAGEREF 索引线索（标书业绩表里常写"项目材料见P429"）：
   python find_in_bids.py --roots ... --keywords 粤电曲界 --show-pageref

输出
----
控制台：按文件聚合的命中清单（文件 -> 命中页码 -> 上下文片段）
JSON（--out）：结构化结果，含 hits[].file/pages/snippets/kind

退出码：0 正常；1 有命中但无输出文件写入失败；2 参数错误。
"""
import argparse
import json
import os
import re
import sys
import zipfile

sys.stdout.reconfigure(encoding="utf-8")

SKIP_DIRS = {"node_modules", "__pycache__", ".git", ".workbuddy_backup"}
SKIP_SUFFIX = (".baiduyun.uploading.cfg",)
SKIP_PREFIX = ("~$", ".~", "_backup")


def iter_files(roots, exts, min_size_kb):
    """遍历 roots 下的候选文档。跳临时文件/云盘残留/备份目录。"""
    seen = set()
    for root in roots:
        root = os.path.abspath(root)
        if os.path.isfile(root):
            yield root
            continue
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS]
            for fn in filenames:
                low = fn.lower()
                if not low.endswith(tuple(exts)):
                    continue
                if fn.startswith(SKIP_PREFIX) or low.endswith(SKIP_SUFFIX):
                    continue
                fp = os.path.join(dirpath, fn)
                if fp in seen:
                    continue
                try:
                    if os.path.getsize(fp) < min_size_kb * 1024:
                        continue
                except OSError:
                    continue
                seen.add(fp)
                yield fp


def read_docx_text(path, max_mb=120):
    """解压读 document.xml 的纯文本。大文件流式读取，避免 600MB+ 标书吃满内存。"""
    try:
        with zipfile.ZipFile(path) as z:
            try:
                info = z.getinfo("word/document.xml")
            except KeyError:
                return ""
            if info.file_size > max_mb * 1024 * 1024:
                # 只读前 max_mb，够用且不会爆内存
                with z.open("word/document.xml") as f:
                    raw = f.read(max_mb * 1024 * 1024)
            else:
                raw = z.read("word/document.xml")
    except (zipfile.BadZipFile, OSError):
        return ""
    xml = raw.decode("utf-8", "ignore")
    xml = re.sub(r"</w:p>", "\n", xml)
    xml = re.sub(r"<[^>]+>", "", xml)
    return xml


def scan_pdf(path, keywords, context=60, show_pageref=False, structure=False):
    """逐页搜索 PDF。返回 hits 列表与结构节点列表。"""
    import pymupdf

    hits, nodes = [], []
    try:
        doc = pymupdf.open(path)
    except Exception as exc:  # 损坏/加密文件
        return hits, nodes, "打开失败: %s" % str(exc)[:80]

    page_count = len(doc)
    for i in range(page_count):
        try:
            text = doc[i].get_text()
        except Exception:
            continue
        if not text:
            continue
        for kw in keywords:
            idx = text.find(kw)
            if idx < 0:
                continue
            snippet = re.sub(r"\s+", " ", text[max(0, idx - context): idx + len(kw) + context]).strip()
            hit = {"page": i + 1, "keyword": kw, "snippet": snippet}
            if show_pageref:
                m = re.search(r"PAGE\s*REF[^\n]{0,12}?(\d{1,4})", text, re.I)
                if m:
                    hit["pageref"] = m.group(1)
            hits.append(hit)
        if structure:
            # 业绩节节点：如"（1）合同""（2）报告""一、合同复印件""业绩七 XXX"
            for line in text.split("\n"):
                s = line.strip()
                if not s or len(s) > 90:
                    continue
                if re.match(r"^[（(]?[1-5１-５][）)]?\s*(合同|报告|备案表|专家审核意见|国企证明|核准文件)", s) \
                        or re.match(r"^[一二三四五六]\s*[、.．]\s*(合同|项目评估报告|评估报告)", s) \
                        or re.match(r"^业绩[一二三四五六七八九十]+", s):
                    nodes.append({"page": i + 1, "title": s})
    doc.close()
    return hits, nodes, None


def main():
    ap = argparse.ArgumentParser(description="跨历史投标文件全文检索定位")
    ap.add_argument("--roots", nargs="+", required=True, help="搜索根目录（可多个）")
    ap.add_argument("--keywords", nargs="+", required=True, help="关键词（任一命中即记录）")
    ap.add_argument("--exts", default=".pdf,.docx", help="扩展名，逗号分隔，默认 .pdf,.docx")
    ap.add_argument("--min-size-kb", type=int, default=200,
                    help="跳过小于该体积的文件（KB，默认200：过滤掉零散附件）")
    ap.add_argument("--max-hits", type=int, default=60, help="最多输出多少个文件（默认60）")
    ap.add_argument("--context", type=int, default=60, help="上下文长度（字符，默认60）")
    ap.add_argument("--structure", action="store_true", help="额外输出业绩节结构节点")
    ap.add_argument("--show-pageref", action="store_true", help="同时报告 PAGEREF 页码线索")
    ap.add_argument("--out", default="", help="JSON 输出路径")
    args = ap.parse_args()

    exts = [e.strip().lower() if e.strip().startswith(".") else "." + e.strip().lower()
            for e in args.exts.split(",") if e.strip()]
    roots = [r for r in args.roots if os.path.exists(r)]
    if not roots:
        print("ERROR: --roots 里没有存在的路径")
        return 2

    files = list(iter_files(roots, exts, args.min_size_kb))
    print("扫描 %d 个候选文档（roots=%s, exts=%s, min=%dKB）"
          % (len(files), len(roots), ",".join(exts), args.min_size_kb))
    print("-" * 78)

    results, total_hit_files = [], 0
    for fp in files:
        low = fp.lower()
        if low.endswith(".pdf"):
            hits, nodes, err = scan_pdf(fp, args.keywords, args.context,
                                        args.show_pageref, args.structure)
        elif low.endswith(".docx"):
            text = read_docx_text(fp)
            hits, nodes, err = [], [], None
            if not text:
                results.append({"file": fp, "kind": "docx", "error": "无文本层/非标准docx"})
                continue
            for kw in args.keywords:
                for m in re.finditer(re.escape(kw), text):
                    snippet = re.sub(r"\s+", " ", text[max(0, m.start() - args.context):
                                                       m.start() + len(kw) + args.context]).strip()
                    hits.append({"page": None, "keyword": kw, "snippet": snippet})
                    if len(hits) >= 40:  # 单文件上限，避免长表格刷屏
                        break
                if len(hits) >= 40:
                    break
        else:
            continue

        if hits or nodes:
            total_hit_files += 1
            pages = sorted({h["page"] for h in hits if h.get("page")})
            rel = os.path.relpath(fp, os.path.commonpath([os.path.abspath(r) for r in roots])) \
                if len(roots) > 0 else fp
            print("\n[命中] %s" % rel)
            if pages:
                print("  页码: %s" % ", ".join(str(p) for p in pages[:25]))
            for h in hits[:6]:
                loc = ("P%s " % h["page"]) if h.get("page") else ""
                print("  - %s%s → %s" % (loc, h["keyword"], h["snippet"][:120]))
            if len(hits) > 6:
                print("  ... 另有 %d 处" % (len(hits) - 6))
            if nodes:
                print("  业绩节点: %s" % " | ".join("%s(P%s)" % (n["title"][:24], n["page"])
                                                  for n in nodes[:8]))
            results.append({
                "file": fp, "kind": "pdf" if low.endswith(".pdf") else "docx",
                "pages": pages, "hits": hits[:40], "nodes": nodes[:20],
                "error": err,
            })
            if len(results) >= args.max_hits:
                print("\n达到 --max-hits=%d，停止。" % args.max_hits)
                break

    print("\n" + "-" * 78)
    print("汇总：%d/%d 个文档命中，%d 个文件记录" % (total_hit_files, len(files), len(results)))
    if total_hit_files == 0:
        print("提示：0 命中常见原因——关键词过长（建议只取项目名主干）、"
              "文件为纯扫描件（无文本层，需 OCR 兜底）、或 min-size-kb 过高。")

    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump({"roots": roots, "keywords": args.keywords,
                       "scanned": len(files), "hits": results}, f,
                      ensure_ascii=False, indent=1)
        print("JSON 已写入: %s" % args.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
