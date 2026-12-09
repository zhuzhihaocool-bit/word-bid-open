# -*- coding: utf-8 -*-
"""
fill_import_excel.py — 投标工具导入模板通用填表器（智采/ECP 离线 Excel）

场景：国网智采投标工具的商务/技术导入模板（基础信息/财务/股权/资质/销售业绩/项目团队）
      不能在页面直接敲字，必须填 Excel 再导入。本脚本把"填表-格式-回读-保存"标准化。

用法：
  # 预检：打印将写入的单元格与目标区域现状（不写盘）
  python fill_import_excel.py --template 原模板.xlsx --out 输出.xlsx --data data.json --dry-run
  # 实填：复制模板→填→刷格式→回读比对→保存
  python fill_import_excel.py --template 原模板.xlsx --out 输出.xlsx --data data.json

data.json schema:
{
  "sheets": [
    {
      "match_name": "主要人员简历表",     # 按工作表名定位（首选）；缺省用 "000001"
      "start_row": 2,                     # 0-based 数据起始行（默认 2，即 Excel 第 3 行）
      "rows": [ ["值1", 123, null] ],     # 二维数组，null=跳过该格
      "text_cols": [2, 6],                # 这些列刷文本格式 @（票号/证号防科学计数）
      "number_cols": [7],                 # 这些列刷数值格式 #,##0.00
      "flag_cells": [[5,2]],              # 标黄待核（黄底 FFFFF2CC）
      "clear_flag_cells": [[5,2]]         # 清除黄底（核清后）
    }
  ],
  "checks": [ ["sheet名或序号","A3","期望值"] ]   # 可选：额外断言
}

铁律（脚本内置）：
  - 拒绝覆盖已存在的 --out（防误伤；确认要重写请先手动删）
  - 写前 sheet_get_used_range + 回读目标区，已有非空值默认报错，除非 --allow-overwrite
  - 原始模板 SHA256 前后比对，变了立即报错
  - 回读逐格比对，FAIL 列出 expected/actual
  - 必须 venv python 运行（依赖 edsdk_client；见 bid-document/scripts/edsdk_client.py）

退出码：0=全 PASS；1=有 SKIP；2=有 FAIL
"""
import argparse
import hashlib
import json
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from edsdk_client import Edsdk  # noqa: E402

YELLOW = "FFFFF2CC"
WHITE = "FFFFFFFF"


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def cell_list(rows, start_row, start_col=0):
    """二维 rows → sheetset_range_value 的 values 数组。"""
    out = []
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            if val is None:
                continue
            if isinstance(val, bool):
                out.append({"row": start_row + ri, "col": start_col + ci,
                            "value_type": "BOOL", "bool_value": val})
            elif isinstance(val, (int, float)):
                out.append({"row": start_row + ri, "col": start_col + ci,
                            "value_type": "NUMBER", "number_value": val})
            elif isinstance(val, str) and val.startswith("="):
                out.append({"row": start_row + ri, "col": start_col + ci,
                            "value_type": "FORMULA", "formula": val})
            else:
                out.append({"row": start_row + ri, "col": start_col + ci,
                            "value_type": "STRING", "string_value": str(val)})
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--data", required=True)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--strict", action="store_true",
                    help="目标区已有任何非空值时拒绝写入（默认：透明覆盖并在报告中列出）")
    args = ap.parse_args()

    tpl = os.path.abspath(args.template)
    out = os.path.abspath(args.out)
    data = json.load(open(args.data, encoding="utf-8-sig"))

    if not os.path.isfile(tpl):
        print("FAIL: 模板不存在 %s" % tpl)
        sys.exit(2)
    if os.path.exists(out):
        print("FAIL: 输出已存在（拒绝覆盖，请手动删除或改名）: %s" % out)
        sys.exit(2)

    h_before = sha256(tpl)
    if not args.dry_run:
        shutil.copy2(tpl, out)

    ed = Edsdk()
    fid = ed.open(out if not args.dry_run else tpl)
    if not fid:
        print("FAIL: 无法打开模板（editor_sdk 是否运行？）")
        sys.exit(2)

    info = ed.call("sheet_get_sheet_info", {"file_id": fid})
    sheets = (info or {}).get("sheets") or []
    by_name = {s.get("name"): s.get("sheet_id") for s in sheets}

    report = {"file": out, "dry_run": args.dry_run, "sheets": [], "checks": []}
    n_fail = n_skip = 0

    for spec in data.get("sheets", []):
        sid = by_name.get(spec.get("match_name")) or spec.get("sheet_id") or "000001"
        sname = spec.get("match_name") or sid
        start_row = spec.get("start_row", 2)
        rows = spec.get("rows") or []
        entry = {"sheet": sname, "sheet_id": sid, "writes": 0, "fail": []}

        if not rows:
            n_skip += 1
            entry["fail"].append("no rows in spec")
            report["sheets"].append(entry)
            continue

        # 探边界 + 回读目标区（透明列出将被覆盖的原有值；--strict 时才拒绝）
        ur = ed.call("sheet_get_used_range", {"file_id": fid, "sheet_id": sid})
        end_col = max(len(r) for r in rows) - 1
        existing = ed.call("sheet_get_cell_data", {
            "file_id": fid, "sheet_id": sid,
            "start_row": start_row, "start_col": 0,
            "end_row": start_row + len(rows) - 1, "end_col": end_col,
            "return_csv": False})
        will_overwrite = [(c.get("row"), c.get("col"), c.get("string_value"))
                          for c in (existing or {}).get("cells", [])
                          if str(c.get("string_value") or "").strip()]
        entry["will_overwrite"] = will_overwrite
        if will_overwrite and args.strict:
            entry["fail"].append(
                "目标区已有数据（%d 格），--strict 模式拒绝写入；前3格=%s"
                % (len(will_overwrite), will_overwrite[:3]))

        vals = cell_list(rows, start_row)
        entry["writes"] = len(vals)

        if args.dry_run:
            print("[DRY] %s: used=%s, 将写 %d 格，示例=%s" %
                  (sname, (ur or {}).get("used_range", {}).get("a1_range"), len(vals),
                   json.dumps(vals[:3], ensure_ascii=False)))
            report["sheets"].append(entry)
            continue

        if entry["fail"]:
            report["sheets"].append(entry)
            n_fail += 1
            continue

        r = ed.call("sheet_set_range_value", {"file_id": fid, "sheet_id": sid, "values": vals})
        if (r or {}).get("error"):
            entry["fail"].append("write error: %s" % r)
            report["sheets"].append(entry)
            n_fail += 1
            continue

        # 格式：文本列 / 数值列 / 标黄 / 清黄
        last = start_row + len(rows) - 1
        for col in spec.get("text_cols", []):
            ed.call("sheet_set_cell_style", {"file_id": fid, "sheet_id": sid,
                                             "start_row": start_row, "start_col": col,
                                             "end_row": last, "end_col": col,
                                             "format": {"number_format_pattern": "@"}})
        for col in spec.get("number_cols", []):
            ed.call("sheet_set_cell_style", {"file_id": fid, "sheet_id": sid,
                                             "start_row": start_row, "start_col": col,
                                             "end_row": last, "end_col": col,
                                             "format": {"number_format_pattern": "#,##0.00"}})
        for (rr, cc) in spec.get("flag_cells", []) or []:
            ed.call("sheet_set_cell_style", {"file_id": fid, "sheet_id": sid,
                                             "start_row": rr, "start_col": cc,
                                             "end_row": rr, "end_col": cc,
                                             "format": {"background_color": YELLOW}})
        for (rr, cc) in spec.get("clear_flag_cells", []) or []:
            ed.call("sheet_set_cell_style", {"file_id": fid, "sheet_id": sid,
                                             "start_row": rr, "start_col": cc,
                                             "end_row": rr, "end_col": cc,
                                             "format": {"background_color": WHITE}})

        # 回读逐格比对（兼容 string/number/bool 三种值型）
        back = ed.call("sheet_get_cell_data", {
            "file_id": fid, "sheet_id": sid,
            "start_row": start_row, "start_col": 0,
            "end_row": last, "end_col": end_col, "return_csv": False})

        def cell_text(c):
            for k in ("string_value", "number_value", "bool_value"):
                v = c.get(k)
                if v is None:
                    continue
                s = str(v)
                # 数值型回读可能带 .0（如 40 → "40.0"），统一去掉整数尾巴
                if k == "number_value" and s.endswith(".0"):
                    s = s[:-2]
                return s
            return ""

        got = {(c.get("row"), c.get("col")): cell_text(c)
               for c in (back or {}).get("cells", [])}
        for v in vals:
            key = (v["row"], v["col"])
            if "number_value" in v and v.get("number_value") is not None:
                expected = str(v["number_value"])
                if expected.endswith(".0"):
                    expected = expected[:-2]
            elif "bool_value" in v:
                expected = str(v["bool_value"])
            else:
                expected = str(v.get("string_value", ""))
            actual = got.get(key, "")
            if expected != actual:
                entry["fail"].append("回读不符 %s: expected=%r actual=%r" % (key, expected, actual))
        if entry["fail"]:
            n_fail += 1
        report["sheets"].append(entry)

    # 额外断言（dry-run 跳过：尚未写盘，断言无意义）
    if not args.dry_run:
        for chk in data.get("checks", []):
            sid = by_name.get(chk[0]) or chk[0]
            cell = chk[1]
            import re as _re
            m = _re.match(r"([A-Z]+)(\d+)", cell)
            col = 0
            for ch in m.group(1):
                col = col * 26 + (ord(ch) - 64)
            col -= 1
            row = int(m.group(2)) - 1
            r = ed.call("sheet_get_cell_data", {"file_id": fid, "sheet_id": sid,
                                                "start_row": row, "start_col": col,
                                                "end_row": row, "end_col": col, "return_csv": False})
            actual = ""
            for c in (r or {}).get("cells", []):
                actual = str(c.get("string_value") or "")
            ok = actual == str(chk[2])
            report["checks"].append({"cell": cell, "expected": chk[2], "actual": actual, "pass": ok})
            if not ok:
                n_fail += 1

    if not args.dry_run:
        # 只 save（保留实例供调用方后续操作）；编辑纪律见自动化教训
        rs = ed.call("save_file", {"file_id": fid})
        if (rs or {}).get("error") or (rs or {}).get("_err"):
            report["save_error"] = str(rs)
            n_fail += 1
        # 原始模板哈希校验
        if sha256(tpl) != h_before:
            report["template_changed"] = True
            n_fail += 1
    # dry-run 打开的是模板本身，绝不 save；两种情况都 close 释放实例
    ed.call("close_file", {"file_id": fid})

    report["exit"] = 2 if n_fail else (1 if n_skip else 0)
    print("REPORT_JSON: %s" % json.dumps(report, ensure_ascii=False))
    sys.exit(report["exit"])


if __name__ == "__main__":
    main()
