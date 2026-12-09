# -*- coding: utf-8 -*-
"""
prepare_submission_upload.py — 递交上传包组装器（国网双渠道·云存储侧）

把一个批次的递交文件组装为云存储平台上传所需的"上传云盘/包X"文件夹：
  1) 价格文件 → 复制并重命名为 开标-<分标名称>-<包X>-<公司全称>.pdf （公告规定命名）
  2) 技术文件 zip（智采最终包）→ 解压全部条目（.gd/.json/.pdf 原名原样，勿改）
  3) 商务文件 zip（智采最终包）→ 同上
校验：目标文件夹内应有 7 个文件（价格1 + 技术3 + 商务3）；缺失/跳过都会报告。

用法：
  python prepare_submission_upload.py --project <项目目录> --subbid "XXX-在用资产评估服务" --pkg 包1
      [--company 某某资产评估土地房地产估价有限公司]
      [--price <价格pdf路径>] [--tech-zip <技术zip路径>] [--biz-zip <商务zip路径>]
      [--out <输出目录>] [--dry-run] [--force]

自动探测（未显式给路径时，在项目目录递归查找；跳过 .workbuddy 隐藏目录）：
  价格 PDF : *价格投标文件*.pdf（排除以"开标-"开头的）
  技术 zip : *+技术文件+*.zip（排除文件名含"原始数据包"的）
  商务 zip : *+商务文件+*.zip（排除文件名含"原始数据包"的）
多个候选时取修改时间最新并打印全部候选提示；强烈建议先 --dry-run 核对。

铁律：
  - 技术/商务文件名一个字符都不要改（公告明文"由智采工具自动生成，请勿修改"）。
  - 价格文件必须重命名为"开标-…"（公告规定命名方式）。
  - 默认绝不覆盖既有文件（除非 --force）。
exit_code: 0 = 完成；1 = 有警告（如跳过已存在文件）；2 = 失败（源缺失/校验不过）。
"""
import argparse
import json
import os
import shutil
import sys
import zipfile

sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

SKIP_DIRS = {".workbuddy", ".workbuddy_tmp_backup", "__pycache__", ".git"}


def log(msg):
    print(msg)


def walk_files(project):
    for root, dirs, files in os.walk(project):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS and not d.startswith(".")]
        for fn in files:
            if fn.startswith("~$"):
                continue
            yield os.path.join(root, fn)


def find_candidates(project, predicate):
    hits = []
    for path in walk_files(project):
        name = os.path.basename(path)
        if predicate(name):
            hits.append(path)
    hits.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return hits


def pick_one(cands, explicit, label):
    if explicit:
        if not os.path.isfile(explicit):
            raise SystemExit("[FAIL] %s 显式路径不存在：%s" % (label, explicit))
        return explicit, []
    if not cands:
        raise SystemExit("[FAIL] 未找到 %s（请在项目中核对文件或用参数显式指定）" % label)
    if len(cands) > 1:
        log("[WARN] %s 有 %d 个候选，取修改时间最新者：" % (label, len(cands)))
        for c in cands:
            log("       - %s" % c)
    return cands[0], cands[1:]


def list_zip_entries(zp):
    with zipfile.ZipFile(zp) as z:
        return [n for n in z.namelist() if not n.endswith("/") and "__MACOSX" not in n
                and not os.path.basename(n).startswith(".")]


def extract_zip(zp, out_dir, dry_run, force, results):
    entries = list_zip_entries(zp)
    for n in entries:
        target = os.path.join(out_dir, os.path.basename(n))
        if os.path.exists(target) and not force:
            results["skipped"].append(target)
            log("  [SKIP] 已存在，跳过：%s" % os.path.basename(target))
            continue
        if not dry_run:
            with zipfile.ZipFile(zp) as z, z.open(n) as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst, length=8 * 1024 * 1024)
        results["written"].append(target)
        log("  [%s] %s" % ("PLAN" if dry_run else "OK", os.path.basename(target)))
    return entries


def main():
    ap = argparse.ArgumentParser(description="递交上传包组装器（云存储侧）")
    ap.add_argument("--project", required=True, help="项目根目录")
    ap.add_argument("--subbid", required=True, help="分标名称，如 XXX-在用资产评估服务")
    ap.add_argument("--pkg", required=True, help="包号，如 包1")
    ap.add_argument("--company", default="某某资产评估土地房地产估价有限公司", help="投标人全称")
    ap.add_argument("--price", default="", help="价格 PDF 路径（默认自动探测）")
    ap.add_argument("--tech-zip", default="", help="技术文件 zip 路径（默认自动探测）")
    ap.add_argument("--biz-zip", default="", help="商务文件 zip 路径（默认自动探测）")
    ap.add_argument("--out", default="", help="输出目录（默认 <项目>/上传云盘/<包号>）")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args()

    project = os.path.abspath(args.project)
    if not os.path.isdir(project):
        raise SystemExit("[FAIL] 项目目录不存在：%s" % project)

    out_dir = args.out or os.path.join(project, "上传云盘", args.pkg)
    price_name = "开标-%s-%s-%s.pdf" % (args.subbid, args.pkg, args.company)

    log("=" * 68)
    log("递交上传包组装%s" % ("（DRY-RUN 预览）" if args.dry_run else ""))
    log("项目：%s" % project)
    log("输出：%s" % out_dir)
    log("-" * 68)

    # 1) 探测三类源文件
    price, _ = pick_one(
        find_candidates(project, lambda n: "价格投标文件" in n and n.lower().endswith(".pdf")
                        and not n.startswith("开标-")),
        args.price, "价格投标文件.pdf")
    tech, _ = pick_one(
        find_candidates(project, lambda n: "+技术文件+" in n and n.lower().endswith(".zip")
                        and "原始数据包" not in n),
        args.tech_zip, "技术文件 zip（智采最终包）")
    biz, _ = pick_one(
        find_candidates(project, lambda n: "+商务文件+" in n and n.lower().endswith(".zip")
                        and "原始数据包" not in n),
        args.biz_zip, "商务文件 zip（智采最终包）")

    log("[源文件]")
    for label, p in [("价格", price), ("技术", tech), ("商务", biz)]:
        log("  %s：%s（%.1f MB）" % (label, p, os.path.getsize(p) / 1048576))

    tech_entries = list_zip_entries(tech)
    biz_entries = list_zip_entries(biz)
    log("[计划写入目标]")
    log("  价格：%s" % price_name)
    for n in tech_entries:
        log("  技术：%s" % os.path.basename(n))
    for n in biz_entries:
        log("  商务：%s" % os.path.basename(n))

    results = {"written": [], "skipped": []}

    if not args.dry_run:
        os.makedirs(out_dir, exist_ok=True)

    # 2) 价格：重命名复制
    price_target = os.path.join(out_dir, price_name)
    if os.path.exists(price_target) and not args.force:
        results["skipped"].append(price_target)
        log("  [SKIP] 已存在，跳过：%s" % price_name)
    else:
        if not args.dry_run:
            shutil.copy2(price, price_target)
        results["written"].append(price_target)
        log("  [%s] %s" % ("PLAN" if args.dry_run else "OK", price_name))

    # 3) 两个 zip 解压（原名原样）
    log("-" * 68)
    extract_zip(tech, out_dir, args.dry_run, args.force, results)
    extract_zip(biz, out_dir, args.dry_run, args.force, results)

    # 4) 校验
    expected = 1 + len(tech_entries) + len(biz_entries)
    log("-" * 68)
    if args.dry_run:
        log("共计划写入 %d 个文件（价格1 + 技术%d + 商务%d）。DRY-RUN：未写入任何文件。"
            % (expected, len(tech_entries), len(biz_entries)))
        log("确认无误后去掉 --dry-run 实跑。")
        code = 0
    else:
        existing = [f for f in os.listdir(out_dir) if os.path.isfile(os.path.join(out_dir, f))]
        log("目标目录现有 %d 个文件（应含本次全部 %d 个）：" % (len(existing), expected))
        missing = [price_name] + [os.path.basename(n) for n in tech_entries + biz_entries]
        missing = [m for m in missing if m not in existing]
        code = 0
        if missing:
            log("[FAIL] 缺失：%s" % ", ".join(missing))
            code = 2
        if results["skipped"]:
            log("[WARN] 有 %d 个文件因已存在被跳过（非 --force）" % len(results["skipped"]))
            code = code or 1
        if code == 0:
            log("[PASS] 上传包就绪：%s" % out_dir)
            log("提示：云存储上传用'投标辅助管理工具'，切勿自行加密；价格=开标-命名，技术/商务=原名勿改。")

    print("[REPORT_JSON] " + json.dumps({
        "out_dir": out_dir, "price": price_name,
        "tech_entries": [os.path.basename(n) for n in tech_entries],
        "biz_entries": [os.path.basename(n) for n in biz_entries],
        "written": len(results["written"]), "skipped": len(results["skipped"]),
        "expected_total": expected, "missing": missing if not args.dry_run else [],
        "exit_code": code,
    }, ensure_ascii=False))
    return code


if __name__ == "__main__":
    sys.exit(main())
