# -*- coding: utf-8 -*-
"""extract_pdf_pages.py — 按页范围从源 PDF 提取子文件（投标附件拆分）。

典型场景：业绩附件按招标要求拆分（业绩N = 合同 + 发票 + 验票），或从
标书 PDF 中按页码抽出某一节直接复用。

config 支持「内联 JSON 字符串」或「JSON 文件路径」：
    [{"out": "业绩01/1_合同.pdf", "pages": "13-20"},
     {"out": "业绩01/2_发票.pdf", "pages": "21"},
     {"out": "业绩01/3_验票.pdf", "pages": "23,25,27"}]

pages 支持 "13-20" / "13" / "13,15,17"。out 为相对路径时基于
--out-dir（默认 config 文件同目录；内联 JSON 时必须给 --out-dir）。
提取完成自动回读验证页数，exit_code: 0 全 PASS / 2 有 FAIL。

用法：
    python extract_pdf_pages.py --src 源.pdf --config '[{"out":"1_合同.pdf","pages":"13-20"}]' --out-dir 输出目录
    python extract_pdf_pages.py --src 源.pdf --config config.json --dry-run

实现说明：真正的提取逻辑在同目录 pdf_attachments.py（extract 子命令，
与 clean_pdf_text / merge_pdf 三合一）。本脚本是独立 CLI 薄壳，方便
不装 MCP 也能单文件使用；依赖 pymupdf。
"""
import argparse
import json
import os
import subprocess
import sys
import tempfile


def main():
    ap = argparse.ArgumentParser(description="按页范围从源 PDF 提取子文件")
    ap.add_argument("--src", required=True, help="源 PDF 路径")
    ap.add_argument("--config", required=True,
                    help='JSON: [{"out":"1_合同.pdf","pages":"13-20"}]，内联 JSON 或 JSON 文件路径')
    ap.add_argument("--out-dir", default=None, help="输出基准目录（默认=config 同目录）")
    ap.add_argument("--dry-run", action="store_true", help="只打印计划不实际提取")
    args = ap.parse_args()

    if not os.path.exists(args.src):
        print("源文件不存在: %s" % args.src, file=sys.stderr)
        return 2

    cfg = args.config
    tmp_fp = None
    if cfg.lstrip().startswith("[") or cfg.lstrip().startswith("{"):
        # 内联 JSON：写入临时文件，避免 Windows 命令行引号转义问题
        parsed = json.loads(cfg)  # 先校验合法性
        if isinstance(parsed, dict):
            parsed = [parsed]
        fd, tmp_fp = tempfile.mkstemp(suffix=".json")
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(parsed, f, ensure_ascii=False)
        cfg = tmp_fp
    elif not os.path.exists(cfg):
        print("config 不是内联 JSON 且文件不存在: %s" % cfg, file=sys.stderr)
        return 2

    try:
        here = os.path.dirname(os.path.abspath(__file__))
        pdf_tools = os.path.join(here, "pdf_attachments.py")
        cmd = [sys.executable, pdf_tools, "extract",
               "--src", args.src, "--config", cfg]
        if args.out_dir:
            cmd += ["--out-dir", args.out_dir]
        if args.dry_run:
            cmd.append("--dry-run")
        return subprocess.call(cmd)
    finally:
        if tmp_fp and os.path.exists(tmp_fp):
            os.remove(tmp_fp)


if __name__ == "__main__":
    sys.exit(main())
