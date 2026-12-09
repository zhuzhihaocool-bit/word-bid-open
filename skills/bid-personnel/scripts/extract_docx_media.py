#!/usr/bin/env python
"""从 .docx 中只读提取全部内嵌图片到指定目录（zipfile 只读，不修改文档）。

用法:
    python extract_docx_media.py <input.docx> <output_dir> [--dry-run]
示例:
    python extract_docx_media.py "002-01-01资产评估师登记卡.docx" "人员/_extracted_imgs"
"""
import argparse
import sys
import zipfile
from pathlib import Path

MEDIA_PREFIX = "word/media/"


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract embedded images from a .docx (read-only).")
    parser.add_argument("input", help="Path to input .docx")
    parser.add_argument("output", help="Output directory for extracted images")
    parser.add_argument("--dry-run", action="store_true", help="Only list images, do not write")
    args = parser.parse_args()

    src = Path(args.input)
    if not src.exists():
        print(f"[ERROR] Input not found: {src}", file=sys.stderr)
        return 1

    out = Path(args.output)
    if not args.dry_run:
        out.mkdir(parents=True, exist_ok=True)

    count = 0
    with zipfile.ZipFile(src) as zf:
        for name in zf.namelist():
            if name.startswith(MEDIA_PREFIX) and not name.endswith("/"):
                filename = Path(name).name
                count += 1
                if args.dry_run:
                    print(f"  {name} ({zf.getinfo(name).file_size} bytes)")
                    continue
                target = out / filename
                with zf.open(name) as fsrc, open(target, "wb") as fdst:
                    fdst.write(fsrc.read())
                print(f"[OK] {target}")

    print(f"Extracted {count} image(s) to {out}" if not args.dry_run else f"Found {count} image(s)")
    return 0


if __name__ == "__main__":
    sys.exit(main())