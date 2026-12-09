# -*- coding: utf-8 -*-
"""
中国资产评估协会网站人员信息提取（截图 + 详情页文本）
适用于投标人员信息汇总：从协会"资产评估师查询"页面按姓名搜索、翻页定位目标机构、
打开详情弹窗，同时保存截图与结构化文本（学历/专业/职称/执业年限/执业经历等）。

依赖: pip install playwright ; playwright install firefox
用法:
    python extract_association.py --names 张华 李四 --org "某某资产评估土地房地产估价有限公司" --output D:/out
    python extract_association.py --names 张华          # 使用脚本内置默认名单/机构
输出:
    <output>/association_data.json  姓名 -> {ok, text(详情页全文), shot(截图路径)}
    <output>/资产评估师_姓名.png     截图（供插入 Word）
"""
import os, time, json, argparse
from playwright.sync_api import sync_playwright

# ===== 默认配置（可被命令行覆盖）=====
URL = "https://uimp.cas.org.cn/info/HangYeXinXiChaXun/ziChanPingGuShiSelect"
TARGET_ORG = "某某资产评估土地房地产估价有限公司"
DEFAULT_NAMES = ["张华", "李四"]
MAX_PAGES = 12
BASE = os.path.dirname(os.path.abspath(__file__))
SHOT_DIR = BASE
DATA_FILE = os.path.join(BASE, "association_data.json")

# 页面元素选择器（协会网站 UI，若站点改版需同步调整）
INPUT_SEL = "#tiaojian"          # 关键字输入框
SEARCH_JS = '$("#btnSelect").click()'  # 查询按钮
TABLE_SEL = ".layui-table-body"  # 结果表格
ORG_CELL = 'td[data-field="orgName"]'  # 机构列
DETAIL_BTN = '[lay-event="barA2"]'     # 详情按钮
NEXT_PAGE = ".layui-laypage-next:not(.layui-disabled)"


def find_row(page, target_org, member_no=None):
    """在结果中查找目标机构所在行（自动翻页），返回详情按钮与位置。

    member_no：目标会员编号。**同名多人时必须传**——2026-10 实测查询"李四"
    同时命中「12190018 某某评估天津分公司」与「12000203 天津中正和」，
    仅按机构名匹配一旦机构名写法有差异就会取错人。
    """
    for page_num in range(1, MAX_PAGES + 1):
        page.wait_for_selector(TABLE_SEL, timeout=15000)
        time.sleep(2)
        rows = page.query_selector_all(f"{TABLE_SEL} tr")
        print(f"  [Page {page_num}] {len(rows)} rows")
        fallback = None
        for i, row in enumerate(rows):
            org_cell = row.query_selector(ORG_CELL)
            if not org_cell:
                continue
            org_text = (org_cell.text_content() or "").strip()
            if target_org not in org_text:
                continue
            btn = row.query_selector(DETAIL_BTN)
            if not btn:
                continue
            if member_no:
                row_text = (row.text_content() or "")
                if member_no not in row_text:
                    print(f"  [SKIP] org match but member_no mismatch: {org_text}")
                    continue
            return btn, f"P{page_num}-R{i + 1}"
        if page_num < MAX_PAGES:
            nxt = page.query_selector(NEXT_PAGE)
            if nxt:
                nxt.evaluate("el => el.click()")
                time.sleep(3)
            else:
                break
    # 兜底：不再盲目取第一行（会取错同名他人），只在未指定 member_no 时告警返回 None
    print("  [WARN] no row matching org" + ("+member_no" if member_no else ""))
    return None, None


def process_one(ctx, page, name, member_no=None):
    """对单个姓名执行查询+截图+文本提取，返回结果 dict

    member_no：同时存在同名的其他人时必填，否则可能截到别人的详情页。
    """
    result = {"name": name, "member_no": member_no, "ok": False,
              "text": "", "shot": "", "same_name": []}
    keywords = [name]
    if len(name) >= 3:  # 部分姓名兜底：去尾字重搜
        keywords.append(name[:-1])
    for kw in keywords:
        try:
            page.goto(URL, wait_until="networkidle")
            time.sleep(2)
            page.fill(INPUT_SEL, kw)
            time.sleep(0.5)
            page.evaluate(SEARCH_JS)
            time.sleep(5)
            # 记录本次同名命中（供人工确认是否取错人）
            try:
                rows = page.query_selector_all(f"{TABLE_SEL} tr")
                for row in rows:
                    org_cell = row.query_selector(ORG_CELL)
                    if not org_cell:
                        continue
                    txt = row.text_content() or ""
                    if name in txt:
                        result["same_name"].append(txt.strip()[:80])
            except Exception:
                pass
            btn, pos = find_row(page, TARGET_ORG, member_no)
            if not btn:
                print(f"  [SKIP] no row for {kw}")
                continue
            # 关键：详情弹窗是新开页面，必须用 expect_page + 真实鼠标点击捕获
            btn.scroll_into_view_if_needed()
            time.sleep(1)
            try:
                with ctx.expect_page(timeout=10000) as pg_info:
                    btn.click()
                pop = pg_info.value
            except Exception:
                print(f"  [NO POPUP] for {kw}")
                continue
            try:
                pop.wait_for_load_state("networkidle")
            except Exception:
                pass
            time.sleep(4)
            t = pop.inner_text("body")
            org_ok = TARGET_ORG in t
            no_ok = (member_no in t) if member_no else True
            if org_ok and no_ok:
                shot = os.path.join(SHOT_DIR, f"资产评估师_{name}.png")
                pop.screenshot(path=shot)
                result.update(ok=True, text=t, shot=shot)
                print(f"  [OK] {name} (kw={kw}) text {len(t)} chars")
                if pop != page:
                    pop.close()
                break
            else:
                print(f"  [FAIL] org/no mismatch for {kw} (org={org_ok}, no={no_ok})")
                if pop != page:
                    pop.close()
        except Exception as e:
            print(f"  [ERR] {kw}: {type(e).__name__} {str(e)[:150]}")
    return result


def main():
    global SHOT_DIR, DATA_FILE, TARGET_ORG, URL
    parser = argparse.ArgumentParser(description="协会网站人员信息提取（截图+文本）")
    parser.add_argument("--names", nargs="*", help="人员名单（覆盖默认）")
    parser.add_argument("--org", help="目标机构名称（默认某某评估）")
    parser.add_argument("--output", help="输出目录（截图与JSON）")
    parser.add_argument("--url", help="查询页URL")
    parser.add_argument("--member-no", help="目标会员编号；有同名他人时必填（如 12190018）")
    parser.add_argument("--headless", action="store_true", help="无头模式（默认有头，便于人工确认同名）")
    args = parser.parse_args()
    if args.output:
        SHOT_DIR = args.output
        os.makedirs(SHOT_DIR, exist_ok=True)
        DATA_FILE = os.path.join(SHOT_DIR, "association_data.json")
    if args.org:
        TARGET_ORG = args.org
    if args.url:
        URL = args.url
    names = args.names if args.names else DEFAULT_NAMES
    member_no = args.member_no

    all_data = {}
    if os.path.exists(DATA_FILE):
        try:
            all_data = json.load(open(DATA_FILE, encoding="utf-8"))
        except Exception:
            all_data = {}

    with sync_playwright() as p:
        browser = p.firefox.launch(headless=args.headless)
        ctx = browser.new_context(viewport={"width": 1600, "height": 1000})
        page = ctx.new_page()
        for i, n in enumerate(names, 1):
            print(f"\n[{i}/{len(names)}] {n}")
            if n in all_data and all_data[n].get("ok"):
                print("  (already have, skip)")
                continue
            all_data[n] = process_one(ctx, page, n, member_no if len(names) == 1 else None)
            hits = all_data[n].get("same_name") or []
            if len(hits) > 1:
                print("  ⚠ 同名命中 %d 条，请确认取对人（建议下次传 --member-no）：" % len(hits))
                for h in hits:
                    print("     ", h)
            time.sleep(2)
        browser.close()

    json.dump(all_data, open(DATA_FILE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("\nDONE. Data:", DATA_FILE)
    for n, r in all_data.items():
        print(("OK  " if r.get("ok") else "FAIL") + " - " + n)


if __name__ == "__main__":
    main()
