import os
import re
import time
import urllib.parse
from datetime import datetime
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

load_dotenv()

MR_EMAIL = "yichun_ding@recika.jp"
MR_PASS = "Ango1234"

EXCEL_PATH = "/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx"
OUTPUT_PATH = "/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx"


def get_sales_history(page, building_name):
    """在mansion-review.jp上搜索建物并获取2025年10月之后的販売履歴"""
    search_url = f"https://www.mansion-review.jp/mansion/?mname={urllib.parse.quote(building_name)}&search=1&direct_search_mname=1&bunjo_type=0"

    try:
        page.goto(search_url, timeout=15000)
    except Exception:
        return []
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)

    # 找物件链接 /mansion/数字.html
    mansion_links = page.locator('a[href$=".html"][href*="/mansion/"]')
    target_href = None
    for i in range(mansion_links.count()):
        href = mansion_links.nth(i).get_attribute('href') or ''
        if re.search(r'/mansion/\d+\.html', href):
            target_href = href if href.startswith('http') else f"https://www.mansion-review.jp{href}"
            break

    if not target_href:
        return []

    try:
        page.goto(target_href, timeout=15000)
    except Exception:
        return []
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)

    # 获取販売履歴表格
    history = page.evaluate("""
        () => {
            const tables = document.querySelectorAll('table');
            for (const t of tables) {
                const headers = Array.from(t.querySelectorAll('th')).map(th => th.textContent.trim());
                const headerText = headers.join(' ');
                if (headerText.includes('販売年月') && headerText.includes('坪単価')) {
                    const rows = t.querySelectorAll('tbody tr, tr');
                    const data = [];
                    for (const r of rows) {
                        const cells = r.querySelectorAll('td');
                        if (cells.length >= 13) {
                            data.push({
                                sales_date: cells[1].textContent.trim(),
                                end_date: cells[2].textContent.trim(),
                                floor: cells[3].textContent.trim(),
                                layout: cells[4].textContent.trim(),
                                direction: cells[5].textContent.trim(),
                                area: cells[7].textContent.trim(),
                                price: cells[9].textContent.trim(),
                                tsubo_price: cells[11].textContent.trim(),
                                m2_price: cells[12].textContent.trim(),
                            });
                        }
                    }
                    return data;
                }
            }
            return [];
        }
    """)

    return history


def main():
    # 读取原始Excel
    wb_src = load_workbook(EXCEL_PATH)
    ws_src = wb_src.active

    # 收集所有物件数据
    properties = []
    for row in range(2, ws_src.max_row + 1):
        prop = {}
        # 只读原始REINS的20列
        for col in range(1, 21):
            prop[ws_src.cell(1, col).value] = ws_src.cell(row, col).value
        properties.append(prop)

    # 获取不同建物名
    buildings = {}
    for idx, prop in enumerate(properties):
        bldg = (prop.get('建物名') or '').strip()
        if bldg:
            if bldg not in buildings:
                buildings[bldg] = []
            buildings[bldg].append(idx)

    print(f"共 {len(properties)} 条物件, {len(buildings)} 个不同建物")

    # 登录mansion-review并查询
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.set_viewport_size({"width": 1280, "height": 900})

        # 登录
        page.goto("https://www.mansion-review.jp/")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)
        page.evaluate("""
            (c) => {
                const form = document.querySelector('#loginArea form');
                if (form) {
                    form.querySelector('input[name="mail"]').value = c.email;
                    form.querySelector('input[name="login_password"]').value = c.password;
                    form.submit();
                }
            }
        """, {"email": MR_EMAIL, "password": MR_PASS})
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        print("✓ マンションレビュー 登录成功\n")

        # 逐建物查询
        all_history = {}
        for idx, (bldg_name, _) in enumerate(buildings.items()):
            print(f"[{idx+1}/{len(buildings)}] {bldg_name}...", end=" ")
            try:
                history = get_sales_history(page, bldg_name)
                all_history[bldg_name] = history
                print(f"→ {len(history)} 件" if history else "→ 0 件")
            except Exception as e:
                print(f"→ エラー: {str(e)[:50]}")
                all_history[bldg_name] = []

        browser.close()

    # 创建新Excel - 每条販売履歴独立一行
    wb = Workbook()
    ws = wb.active
    ws.title = "REINS物件+MR販売履歴"

    # 样式
    header_font = Font(bold=True, color="FFFFFF", size=10)
    green_fill = PatternFill(start_color="4A7A3D", end_color="4A7A3D", fill_type="solid")
    blue_fill = PatternFill(start_color="2E6DA4", end_color="2E6DA4", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    # REINS原始列名
    reins_headers = ["No.", "物件番号", "物件種目", "価格", "専有面積", "㎡単価",
                     "坪単価", "所在地", "建物名", "所在階", "間取", "用途地域",
                     "取引態様", "取引状況", "管理費", "沿線駅", "交通", "築年月",
                     "商号（業者名）", "電話番号"]

    # MR販売履歴列名
    mr_headers = ["MR販売年月", "MR販売終了", "MR販売価格(万円)",
                  "MR坪単価(万円)", "MR㎡単価(万円)", "MR所在階",
                  "MR間取り", "MR専有面積(㎡)", "MR向き"]

    all_headers = reins_headers + mr_headers

    # 写表头
    for col, header in enumerate(all_headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = green_fill if col <= len(reins_headers) else blue_fill
        cell.alignment = header_align
        cell.border = thin_border

    # 写数据
    out_row = 2
    for prop in properties:
        bldg = (prop.get('建物名') or '').strip()
        history = all_history.get(bldg, [])

        if not history:
            # 无履歴，只写REINS数据，MR列留空
            for col, h in enumerate(reins_headers, 1):
                cell = ws.cell(row=out_row, column=col, value=prop.get(h, ''))
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center")
            for col in range(len(reins_headers) + 1, len(all_headers) + 1):
                cell = ws.cell(row=out_row, column=col, value="-")
                cell.border = thin_border
            out_row += 1
        else:
            # 每条履歴一行，REINS数据重复
            for h_item in history:
                # REINS列
                for col, h in enumerate(reins_headers, 1):
                    cell = ws.cell(row=out_row, column=col, value=prop.get(h, ''))
                    cell.border = thin_border
                    cell.alignment = Alignment(vertical="center")

                # MR列
                mr_col_start = len(reins_headers) + 1
                mr_values = [
                    h_item.get('sales_date', ''),
                    h_item.get('end_date', ''),
                    h_item.get('price', ''),
                    h_item.get('tsubo_price', ''),
                    h_item.get('m2_price', ''),
                    h_item.get('floor', ''),
                    h_item.get('layout', ''),
                    h_item.get('area', ''),
                    h_item.get('direction', ''),
                ]
                for j, val in enumerate(mr_values):
                    cell = ws.cell(row=out_row, column=mr_col_start + j, value=val)
                    cell.border = thin_border
                    cell.alignment = Alignment(vertical="center")

                out_row += 1

    # 列宽
    col_widths = [5, 16, 12, 12, 10, 10, 10, 25, 22, 8, 8, 8, 8, 8, 10, 18, 10, 16, 20, 14,
                  12, 12, 14, 12, 12, 10, 10, 12, 8]
    for i, w in enumerate(col_widths[:len(all_headers)], 1):
        col_letter = chr(64 + i) if i <= 26 else chr(64 + (i - 1) // 26) + chr(64 + (i - 1) % 26 + 1)
        ws.column_dimensions[col_letter].width = w

    ws.freeze_panes = "A2"

    wb.save(OUTPUT_PATH)
    print(f"\n✓ 新Excel保存完成: {OUTPUT_PATH}")
    print(f"  总行数: {out_row - 1} (含表头)")
    print(f"  REINS列: {len(reins_headers)} 列")
    print(f"  MR列: {len(mr_headers)} 列")


if __name__ == "__main__":
    main()
