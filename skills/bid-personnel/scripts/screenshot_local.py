# -*- coding: utf-8 -*-
"""
协会网站人员信息查询截图工具
支持自动翻页、机构验证、弹窗处理、部分姓名兜底搜索、失败自动重试

Usage:
    python screenshot.py [--output DIR] [--org 机构名]

配置说明:
    - APPRAISERS: 需要截图的人员名单
    - TARGET_ORG: 目标机构名称
    - URL: 协会网站查询页面
"""

import os
import time
import asyncio
import argparse
from playwright.async_api import async_playwright

# ==================== 配置区域 ====================

# 需要截图的人员名单
APPRAISERS = [
    "李四", "黄秀梅", "某某", "某某", "王素香",
    "陈松", "某丙", "朱洪亮", "徐龙", "段振强",
]

# 目标机构名称（必须完全匹配）
TARGET_ORG = "某某资产评估土地房地产估价有限公司"

# 协会网站查询页面 URL
URL = "https://uimp.cas.org.cn/info/HangYeXinXiChaXun/ziChanPingGuShiSelect"

# 保存目录（默认为脚本所在目录）
SAVE_DIR = os.path.dirname(os.path.abspath(__file__))

# 最大翻页数（常见姓名可能多页，建议 10）
MAX_PAGES = 10

# ==================== 核心功能 ====================


async def find_target_row(page, target_org, max_pages=MAX_PAGES):
    """
    在搜索结果中查找目标机构的行（支持翻页）

    Args:
        page: Playwright page 对象
        target_org: 目标机构名称
        max_pages: 最大翻页数

    Returns:
        tuple: (detail_btn, position) 详情按钮和位置信息
    """
    try:
        # 等待表格加载
        await page.wait_for_selector(".layui-table-body", timeout=10000)
        await asyncio.sleep(2)

        for page_num in range(1, max_pages + 1):
            print(f"  [Page {page_num}]")

            # 获取所有行
            rows = await page.query_selector_all(".layui-table-body tr")
            print(f"    Found {len(rows)} result(s)")

            # 遍历查找目标机构
            for i, row in enumerate(rows):
                org_cell = await row.query_selector('td[data-field="orgName"]')
                if org_cell:
                    org_text = await org_cell.text_content()
                    org_clean = org_text.strip()
                    if len(rows) <= 10:
                        print(f"    Row {i+1}: {org_clean[:60]}")

                    if target_org in org_text:
                        print(f"    [OK] Row {i+1} matches target")
                        detail_btn = await row.query_selector('[lay-event="barA2"]')
                        if detail_btn:
                            return detail_btn, f"P{page_num}-R{i+1}"

            # 尝试点击下一页
            if page_num < max_pages:
                next_btn = await page.query_selector(".layui-laypage-next:not(.layui-disabled)")
                if next_btn:
                    print(f"    Clicking next page...")
                    await next_btn.evaluate('el => el.click()')
                    await asyncio.sleep(3)
                else:
                    print(f"    [END] Last page reached")
                    break

        # 未找到目标，返回第一个结果
        rows = await page.query_selector_all(".layui-table-body tr")
        if rows:
            print(f"  [WARN] No target found, using first result")
            first_btn = await rows[0].query_selector('[lay-event="barA2"]')
            if first_btn:
                return first_btn, "P1-R1"

        return None, None

    except Exception as e:
        print(f"  [ERROR] find_target_row: {e}")
        return None, None


async def screenshot_person(page, name, index, total, target_org=TARGET_ORG):
    """
    为单个人物截图

    Args:
        page: Playwright page 对象
        name: 人员姓名
        index: 当前序号
        total: 总人数
        target_org: 目标机构名称

    Returns:
        tuple: (bool, actual_name) 是否成功、实际登记姓名（可能因部分姓名搜索而不同）
    """
    filename = f"资产评估师_{name}.png"
    filepath = os.path.join(SAVE_DIR, filename)

    print(f"\n[{index}/{total}] {name}")

    # 搜索关键字列表：优先精确姓名，失败时退化为部分姓名（去尾字）
    # 例：名单"卞婧孀"在系统登记为"卞婧嬏"，精确搜索 0 结果，
    # 用"卞婧"部分搜索即可定位（详情页验证机构仍可把关）
    search_keywords = [name]
    if len(name) >= 3:
        search_keywords.append(name[:-1])

    for keyword in search_keywords:
        ok, actual = await try_screenshot(page, keyword, name, filepath, target_org)
        if ok:
            return True, actual

    return False, name


async def try_screenshot(page, keyword, name, filepath, target_org):
    """用指定关键字执行一次查询+截图，返回 (ok, actual_name)"""
    print(f"  [Search keyword: {keyword}]")
    try:
        # 1. 打开查询页面
        await page.goto(URL)
        await page.wait_for_load_state("networkidle")
        await asyncio.sleep(2)
        print("  [1] Page loaded")

        # 2. 输入姓名
        await page.fill("#tiaojian", keyword)
        await asyncio.sleep(0.5)
        print(f"  [2] Typed: {keyword}")

        # 3. 点击查询
        print("  [3] Clicking search...")
        await page.evaluate('$("#btnSelect").click()')
        await asyncio.sleep(5)

        # 4. 查找目标机构
        print("  [4] Searching for target...")
        detail_btn, pos = await find_target_row(page, target_org)

        if not detail_btn:
            print(f"  [SKIP] No detail button found for keyword '{keyword}'")
            return False, name

        # 5. 点击详情
        print(f"  [5] Clicking detail at {pos}...")
        await detail_btn.evaluate('el => el.click()')
        await asyncio.sleep(3)

        # 6. 获取弹窗
        context = page.context
        pages = context.pages
        popup = pages[-1] if len(pages) > 1 else page

        if popup != page:
            await popup.wait_for_load_state("networkidle")
            await asyncio.sleep(3)
            print("  [6] Popup opened")

        # 7. 验证机构
        print("  [7] Verifying organization...")
        page_text = await popup.text_content("body")

        if target_org in page_text:
            print(f"  [OK] Confirmed: {target_org}")

            # 提取详情页中的实际登记姓名（表格姓名列，防止部分姓名搜索截错人）
            actual = name
            try:
                name_cell = await popup.query_selector("text=执业会员")  # 仅确认页面类型
            except Exception:
                pass
            # 详情页通常含"姓名"标签，尝试提取
            try:
                rows_text = await popup.query_selector_all("td, .layui-table-cell")
                for cell in rows_text:
                    t = (await cell.text_content()).strip()
                    if keyword in t and len(t) <= 10 and name not in t:
                        actual = t
                        break
            except Exception:
                pass

            # 8. 截图
            await popup.screenshot(path=filepath)
            print(f"  [8] Screenshot saved")

            if popup != page:
                await popup.close()

            if os.path.exists(filepath):
                size = os.path.getsize(filepath)
                print(f"  [OK] Saved: {os.path.basename(filepath)} ({size} bytes)")
                return True, actual
        else:
            print(f"  [FAIL] Organization mismatch!")
            debug_file = os.path.join(SAVE_DIR, f"debug_{name}_wrong_org.png")
            await popup.screenshot(path=debug_file)

            if popup != page:
                await popup.close()
            return False, name

    except Exception as e:
        print(f"  [FAIL] {e}")
        import traceback
        traceback.print_exc()
        return False, name

    return False, name


async def run(names, target_org):
    """主执行函数"""
    print("=" * 60)
    print("  协会网站人员截图工具")
    print("=" * 60)
    print(f"  目标机构：{target_org}")
    print(f"  人员数量：{len(names)}")
    print(f"  保存目录：{SAVE_DIR}")
    print("=" * 60)

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False, channel='chrome')
        context = await browser.new_context(viewport={"width": 1600, "height": 1000})
        page = await context.new_page()

        results = []
        for i, name in enumerate(names, 1):
            ok, actual = await screenshot_person(page, name, i, len(names), target_org)
            results.append({"name": name, "ok": ok, "actual": actual})
            await asyncio.sleep(2)

        await browser.close()

    return results


def write_report(results, retry=False):
    report_path = os.path.join(SAVE_DIR, "screenshot_report.txt")
    with open(report_path, "w", encoding="utf-8") as f:
        f.write(f"截图报告\n")
        f.write(f"时间：{time.strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"{'重试后' if retry else '首次'} 成功：{sum(1 for r in results if r['ok'])}/{len(results)}\n\n")
        for r in results:
            status = "OK" if r["ok"] else "FAIL"
            extra = f" (实际登记: {r['actual']})" if r.get("actual") and r["actual"] != r["name"] else ""
            f.write(f"{status} - {r['name']}{extra}\n")
    print(f"\n报告已保存：{report_path}")


def main():
    global SAVE_DIR, TARGET_ORG
    parser = argparse.ArgumentParser(description="协会网站人员截图工具")
    parser.add_argument("--output", help="截图保存目录")
    parser.add_argument("--org", help="目标机构名称")
    parser.add_argument("--names", nargs="*", help="人员名单（覆盖脚本内置名单）")
    args = parser.parse_args()

    if args.output:
        SAVE_DIR = args.output
        os.makedirs(SAVE_DIR, exist_ok=True)
    if args.org:
        TARGET_ORG = args.org
    names = args.names if args.names else APPRAISERS

    # 首次执行
    results = asyncio.run(run(names, TARGET_ORG))
    write_report(results)

    print("\n" + "=" * 60)
    success = sum(1 for r in results if r["ok"])
    print(f"  首次完成：{success}/{len(results)}")
    print("=" * 60)

    # 自动重试失败人员
    failed = [r["name"] for r in results if not r["ok"]]
    if failed:
        print(f"\n失败 {len(failed)} 人，开始自动重试: {failed}")
        retry_results = asyncio.run(run(failed, TARGET_ORG))
        retry_map = {r["name"]: r for r in retry_results}
        for r in results:
            if not r["ok"] and r["name"] in retry_map:
                r.update(retry_map[r["name"]])
        write_report(results, retry=True)

    print("\n" + "=" * 60)
    success = sum(1 for r in results if r["ok"])
    print(f"  最终完成：{success}/{len(results)}")
    for r in results:
        if not r["ok"]:
            print(f"    FAIL - {r['name']}")
        elif r.get("actual") and r["actual"] != r["name"]:
            print(f"    NOTE - {r['name']} 实际登记为 {r['actual']}")
    print("=" * 60)


if __name__ == "__main__":
    main()
