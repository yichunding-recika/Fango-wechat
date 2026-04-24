"""
REINS 数据爬取
==============
完整流程：
  1. 登录 REINS
  2. 进入売買物件検索
  3. 填写搜索条件（東京都 新宿区・文京区・渋谷区、売マンション、在庫、所有権のみ、価格5000万円〜25000万円、専有面積45㎡以上、当日）
  4. 执行搜索
  5. 翻页抓取数据 + 获取詳細信息（バルコニー方向 + 地上階層）
  6. 计算築年数（当前年份 - 建築年份）
  7. 登录マンションレビュー，以每条物件的【建物名】搜索，获取全部販売履歴
  8. 导出 Excel → REINS_売買物件_YYYYMMDD.xlsx（含 MR 販売履歴）

运行方法：
  python REINS数据爬取.py
"""

import os
import re
import urllib.parse
from datetime import datetime
from collections import defaultdict, OrderedDict

from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")

# MR ログイン情報
MR_EMAIL = "yichun_ding@recika.jp"
MR_PASSWORD = "Ango1234"

# MR 平均㎡単価の起算年月
MR_AVG_FROM_YEAR = 2025
MR_AVG_FROM_MONTH = 10

# 样式定义
THIN_BORDER = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
GREEN_FILL = PatternFill(start_color="4A7A3D", end_color="4A7A3D", fill_type="solid")
BLUE_FILL = PatternFill(start_color="2E6DA4", end_color="2E6DA4", fill_type="solid")
ORANGE_FILL = PatternFill(start_color="E67E22", end_color="E67E22", fill_type="solid")
RED_FILL = PatternFill(start_color="C0392B", end_color="C0392B", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center")

# REINS 列映射
REINS_COLUMN_MAP = [
    (0, "No."),
    (3, "物件番号"),
    (4, "物件種目"),
    (8, "価格"),
    (5, "専有面積"),
    (10, "㎡単価"),
    (-4, "MR平均㎡単価"),
    (-5, "MR乖離率"),
    (17, "坪単価"),
    (6, "所在地"),
    (11, "建物名"),
    (12, "所在階"),
    (-2, "地上階層"),
    (13, "間取"),
    (-1, "バルコニー方向"),
    (9, "用途地域"),
    (7, "取引態様"),
    (14, "取引状況"),
    (15, "管理費"),
    (18, "沿線駅"),
    (19, "交通"),
    (23, "築年月"),
    (-3, "築年数"),
    (21, "商号（業者名）"),
    (25, "電話番号"),
]
REINS_HEADERS = [name for _, name in REINS_COLUMN_MAP]

# MR 販売履歴列名
MR_HEADERS = [
    "MR販売年月", "MR販売終了", "MR販売価格(万円)", "MR坪単価(万円)",
    "MR㎡単価(万円)", "MR所在階", "MR間取り", "MR専有面積(㎡)", "MR向き",
]


def extract_detail_info(page):
    """从当前詳細页面提取バルコニー方向和地上階層"""
    return page.evaluate("""
        () => {
            const body = document.body.innerText;
            const lines = body.split('\\n');
            let balcony = '';
            let floors = '';
            for (let i = 0; i < lines.length; i++) {
                const line = lines[i].trim();
                if (line === 'バルコニー方向') {
                    const val = (lines[i+1] || '').trim();
                    if (!val.includes('増改築') && !val.includes('年月')) {
                        balcony = val;
                    }
                }
                if (line === '地上階層') {
                    const val = (lines[i+1] || '').trim();
                    if (!val.includes('地下') && !val.includes('所在')) {
                        floors = val;
                    }
                }
            }
            return {balcony: balcony, floors: floors};
        }
    """)


def mr_login(page):
    """マンションレビューにログインする"""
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
    """, {"email": MR_EMAIL, "password": MR_PASSWORD})
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(3000)
    print("✓ マンションレビュー ログイン成功")


def get_sales_history(page, building_name):
    """建物名で MR を検索し、販売履歴を全件取得する"""
    search_url = (
        f"https://www.mansion-review.jp/mansion/"
        f"?mname={urllib.parse.quote(building_name)}"
        f"&search=1&direct_search_mname=1&bunjo_type=0"
    )

    try:
        page.goto(search_url, timeout=15000)
    except Exception:
        return []
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)

    # 物件リンクを探す (/mansion/数字.html) — 建物名完全一致を優先
    mansion_links = page.locator('a[href$=".html"][href*="/mansion/"]')
    target_href = None
    # 全候補を取得
    candidates = []
    for i in range(mansion_links.count()):
        href = mansion_links.nth(i).get_attribute('href') or ''
        if re.search(r'/mansion/\d+\.html', href):
            link_text = mansion_links.nth(i).inner_text().strip()
            full_href = href if href.startswith('http') else f"https://www.mansion-review.jp{href}"
            candidates.append((link_text, full_href))

    if not candidates:
        return []

    # 完全一致マッチ（REINS建物名の全角/半角・スペースを正規化して比較）
    import unicodedata
    def normalize(s):
        s = unicodedata.normalize('NFKC', s)
        s = re.sub(r'\s+', '', s)
        return s.upper()

    norm_building = normalize(building_name)
    for text, href in candidates:
        if normalize(text) == norm_building:
            target_href = href
            break

    # 完全一致がなければ未検索物件として扱う（空リストを返す）
    if not target_href:
        return []

    try:
        page.goto(target_href, timeout=15000)
    except Exception:
        return []
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)

    # 販売履歴テーブルを取得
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


def login_search_export():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()

        # ===== STEP 1: 登录 REINS =====
        page.goto("https://system.reins.jp/login/main/KG/GKG001200")
        page.wait_for_load_state("networkidle")
        username_input = page.locator('input[type="text"]').first
        username_input.wait_for(timeout=15000)
        username_input.click()
        username_input.type(USERNAME, delay=50)
        password_input = page.locator('input[type="password"]').first
        password_input.click()
        password_input.type(PASSWORD, delay=50)
        page.locator('label:has-text("遵守します")').click()
        page.wait_for_timeout(1000)
        page.locator('button:has-text("ログイン")').first.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        print("✓ REINS 登录成功")

        # ===== STEP 2: 进入売買物件検索 =====
        page.locator('text=売買 物件検索').first.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        # ===== STEP 3: 填写搜索条件 =====
        page.locator('label:has-text("在庫")').first.click()
        page.wait_for_timeout(300)

        shubetsu_select = page.locator('span:has-text("物件種別１")').first.locator('..').locator('..').locator('select').first
        shubetsu_select.select_option(value="03")
        page.wait_for_timeout(500)

        page.locator('label:has-text("所有権のみ")').first.click()
        page.wait_for_timeout(300)

        # 所在地1: 東京都 新宿区
        todofuken_inputs = page.locator('span:has-text("都道府県名")')
        shozaichi1_inputs = page.locator('span:has-text("所在地名１")')

        todofuken_inputs.nth(0).locator('../..').locator('input.p-textbox-input').first.click()
        todofuken_inputs.nth(0).locator('../..').locator('input.p-textbox-input').first.fill('東京都')
        todofuken_inputs.nth(0).locator('../..').locator('input.p-textbox-input').first.dispatch_event('change')
        page.wait_for_timeout(500)

        shozaichi1_inputs.nth(0).locator('../..').locator('input.p-textbox-input').first.click()
        shozaichi1_inputs.nth(0).locator('../..').locator('input.p-textbox-input').first.fill('新宿区')
        shozaichi1_inputs.nth(0).locator('../..').locator('input.p-textbox-input').first.dispatch_event('change')
        page.wait_for_timeout(500)

        # 所在地2: 東京都 文京区
        todofuken_inputs.nth(1).locator('../..').locator('input.p-textbox-input').first.click()
        todofuken_inputs.nth(1).locator('../..').locator('input.p-textbox-input').first.fill('東京都')
        todofuken_inputs.nth(1).locator('../..').locator('input.p-textbox-input').first.dispatch_event('change')
        page.wait_for_timeout(500)

        shozaichi1_inputs.nth(1).locator('../..').locator('input.p-textbox-input').first.click()
        shozaichi1_inputs.nth(1).locator('../..').locator('input.p-textbox-input').first.fill('文京区')
        shozaichi1_inputs.nth(1).locator('../..').locator('input.p-textbox-input').first.dispatch_event('change')
        page.wait_for_timeout(500)

        # 所在地3: 東京都 渋谷区
        todofuken_inputs.nth(2).locator('../..').locator('input.p-textbox-input').first.click()
        todofuken_inputs.nth(2).locator('../..').locator('input.p-textbox-input').first.fill('東京都')
        todofuken_inputs.nth(2).locator('../..').locator('input.p-textbox-input').first.dispatch_event('change')
        page.wait_for_timeout(500)

        shozaichi1_inputs.nth(2).locator('../..').locator('input.p-textbox-input').first.click()
        shozaichi1_inputs.nth(2).locator('../..').locator('input.p-textbox-input').first.fill('渋谷区')
        shozaichi1_inputs.nth(2).locator('../..').locator('input.p-textbox-input').first.dispatch_event('change')
        page.wait_for_timeout(500)

        # 価格 5000万円〜25000万円
        kakaku_inputs = page.locator('span:has-text("価格")').first.locator('../..').locator('input.p-textbox-input')
        kakaku_inputs.nth(0).click()
        kakaku_inputs.nth(0).fill('5000')
        kakaku_inputs.nth(0).dispatch_event('change')
        page.wait_for_timeout(300)
        kakaku_inputs.nth(1).click()
        kakaku_inputs.nth(1).fill('25000')
        kakaku_inputs.nth(1).dispatch_event('change')
        page.wait_for_timeout(300)

        senyuu_input = page.locator('span:has-text("専有面積")').first.locator('../..').locator('input.p-textbox-input').first
        senyuu_input.click()
        senyuu_input.fill('45')
        senyuu_input.dispatch_event('change')
        page.wait_for_timeout(300)

        touroku_section = page.locator('span:has-text("登録年月日")').first.locator('../../..')
        touroku_section.locator('label:has-text("当日")').click()
        page.wait_for_timeout(300)

        henkou_section = page.locator('span:has-text("変更年月日")').first.locator('../../..')
        henkou_section.locator('label:has-text("当日")').click()
        page.wait_for_timeout(300)

        # ===== STEP 4: 执行搜索 =====
        search_btn = page.locator('button:has-text("検索")').last
        search_btn.scroll_into_view_if_needed()
        page.wait_for_timeout(500)
        search_btn.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(5000)
        print("✓ REINS 搜索完成")

        # ===== STEP 5: 翻页抓取数据 + 获取詳細信息 =====
        all_data = []
        balcony_directions = []
        floor_counts = []
        page_num = 1
        total_count = 0

        while True:
            data = page.evaluate("""
                () => {
                    const rows = document.querySelectorAll('.p-table-body-row');
                    const items = [];
                    for (const row of rows) {
                        const cells = row.querySelectorAll('.p-table-body-item');
                        const cellTexts = [];
                        for (const cell of cells) {
                            cellTexts.push(cell.innerText.trim().replace(/\\n/g, ' '));
                        }
                        items.push(cellTexts);
                    }
                    return items;
                }
            """)
            all_data.extend(data)
            row_count = len(data)
            print(f"  第{page_num}页: {row_count} 条，获取詳細信息...")

            rows = page.locator('.p-table-body-row')
            for i in range(row_count):
                total_count += 1
                row = rows.nth(i)
                detail_btn = row.locator('button:has-text("詳細")')
                if detail_btn.count() > 0:
                    detail_btn.click()
                    page.wait_for_load_state("networkidle")
                    page.wait_for_timeout(1500)

                    info = extract_detail_info(page)
                    balcony_directions.append(info['balcony'])
                    floor_counts.append(info['floors'])
                    print(f"    [{total_count}] 地上階層: {info['floors'] or '(空)'} | バルコニー方向: {info['balcony'] or '(空)'}")

                    page.go_back()
                    page.wait_for_load_state("networkidle")
                    page.wait_for_timeout(1500)
                else:
                    balcony_directions.append('')
                    floor_counts.append('')

            next_btn = page.locator('li.page-item:has(.p-pagination-next-icon) button.page-link').first
            parent_li = page.locator('li.page-item:has(.p-pagination-next-icon)').first
            if next_btn.count() > 0:
                if 'disabled' in (parent_li.get_attribute('class') or ''):
                    break
                try:
                    next_btn.first.click()
                    page.wait_for_load_state("networkidle")
                    page.wait_for_timeout(3000)
                    page_num += 1
                except Exception:
                    break
            else:
                break

        print(f"✓ REINS 共获取 {len(all_data)} 条数据")
        print(f"✓ バルコニー方向: {sum(1 for d in balcony_directions if d)}/{len(balcony_directions)} 有值")
        print(f"✓ 地上階層: {sum(1 for d in floor_counts if d)}/{len(floor_counts)} 有值")

        # 关闭 REINS 浏览器
        browser.close()

        # ===== 构建 REINS 物件数据（用于后续写入 Excel） =====
        reins_rows = []
        for row_idx, item in enumerate(all_data):
            row_data = {}
            for col_idx, (cell_index, col_name) in enumerate(REINS_COLUMN_MAP):
                if cell_index == -1:
                    value = balcony_directions[row_idx] if row_idx < len(balcony_directions) else ""
                elif cell_index == -2:
                    value = floor_counts[row_idx] if row_idx < len(floor_counts) else ""
                elif cell_index == -3:
                    chiku_nengetsu = item[23] if 23 < len(item) else ""
                    value = ""
                    if chiku_nengetsu:
                        m = re.search(r'(\d{4})', chiku_nengetsu)
                        if m:
                            built_year = int(m.group(1))
                            value = datetime.now().year - built_year
                elif cell_index == -4:
                    # MR平均㎡単価（后续 MR 获取后再填入）
                    value = ""
                elif cell_index == -5:
                    # MR乖離率（后续 MR 获取后再计算）
                    value = ""
                else:
                    value = item[cell_index] if cell_index < len(item) else ""
                row_data[col_name] = value
            reins_rows.append(row_data)

        # ===== STEP 7: 登录 MR + 获取販売履歴 =====
        print("\n" + "=" * 50)
        print("STEP 7: マンションレビュー 販売履歴取得")
        print("=" * 50)

        # 提取建物名（去重，保持顺序）
        buildings = OrderedDict()
        for idx, row_data in enumerate(reins_rows):
            bldg = (row_data.get('建物名') or '').strip()
            if bldg:
                if bldg not in buildings:
                    buildings[bldg] = []
                buildings[bldg].append(idx)

        print(f"共 {len(reins_rows)} 条物件, {len(buildings)} 栋建物")

        browser2 = p.chromium.launch(headless=False)
        page2 = browser2.new_page()

        mr_login(page2)

        all_history = {}
        for idx, bldg_name in enumerate(buildings.keys()):
            print(f"  [{idx+1}/{len(buildings)}] {bldg_name}...", end=" ")
            try:
                history = get_sales_history(page2, bldg_name)
                all_history[bldg_name] = history
                print(f"→ {len(history)} 件")
            except Exception as e:
                print(f"→ エラー: {str(e)[:50]}")
                all_history[bldg_name] = []

        browser2.close()

        # ===== STEP 8: 导出 Excel（REINS + MR 合并） =====
        print("\n" + "=" * 50)
        print("STEP 8: Excel 导出")
        print("=" * 50)

        wb = Workbook()

        # ----- Sheet 1: REINS物件一覧 -----
        ws_reins = wb.active
        ws_reins.title = "REINS物件一覧"

        for col, header in enumerate(REINS_HEADERS, 1):
            cell = ws_reins.cell(row=1, column=col, value=header)
            cell.font = HEADER_FONT
            cell.fill = GREEN_FILL
            cell.alignment = HEADER_ALIGN
            cell.border = THIN_BORDER

        for row_idx, row_data in enumerate(reins_rows, 2):
            for col_idx, header in enumerate(REINS_HEADERS, 1):
                cell = ws_reins.cell(row=row_idx, column=col_idx, value=row_data.get(header, ""))
                cell.border = THIN_BORDER
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        col_widths_reins = [5, 16, 14, 14, 12, 14, 12, 12, 28, 22, 8, 10, 8, 14, 10, 10, 10, 10, 18, 12, 18, 8, 20, 15]
        for i, width in enumerate(col_widths_reins, 1):
            ws_reins.column_dimensions[get_column_letter(i)].width = width
        ws_reins.freeze_panes = "A2"

        # ----- Sheet 2: REINS物件+MR販売履歴 -----
        all_headers = REINS_HEADERS + MR_HEADERS
        ws_mr = wb.create_sheet("REINS物件+MR販売履歴")

        for col, header in enumerate(all_headers, 1):
            cell = ws_mr.cell(row=1, column=col, value=header)
            cell.font = HEADER_FONT
            cell.fill = GREEN_FILL if col <= len(REINS_HEADERS) else BLUE_FILL
            cell.alignment = HEADER_ALIGN
            cell.border = THIN_BORDER

        out_row = 2
        no_mr_rows = []

        for row_data in reins_rows:
            bldg = (row_data.get('建物名') or '').strip()
            history = all_history.get(bldg, [])

            if not history:
                no_mr_rows.append(row_data)
            else:
                for h_item in history:
                    for col, header in enumerate(REINS_HEADERS, 1):
                        cell = ws_mr.cell(row=out_row, column=col, value=row_data.get(header, ''))
                        cell.border = THIN_BORDER
                        cell.alignment = Alignment(vertical="center")

                    mr_values = [
                        h_item.get('sales_date', ''), h_item.get('end_date', ''),
                        h_item.get('price', ''), h_item.get('tsubo_price', ''),
                        h_item.get('m2_price', ''), h_item.get('floor', ''),
                        h_item.get('layout', ''), h_item.get('area', ''),
                        h_item.get('direction', ''),
                    ]
                    for j, val in enumerate(mr_values):
                        cell = ws_mr.cell(row=out_row, column=len(REINS_HEADERS) + 1 + j, value=val)
                        cell.border = THIN_BORDER
                        cell.alignment = Alignment(vertical="center")
                    out_row += 1

        col_widths_mr = [5, 16, 12, 12, 10, 10, 10, 25, 22, 8, 10, 8, 14, 8, 8, 8, 10, 18, 10, 16, 8, 20, 14,
                         12, 12, 14, 12, 12, 10, 10, 12, 8]
        for i, w in enumerate(col_widths_mr[:len(all_headers)], 1):
            ws_mr.column_dimensions[get_column_letter(i)].width = w
        ws_mr.freeze_panes = "A2"

        # ----- Sheet 3: 未検索物件 -----
        ws_no = wb.create_sheet("未検索物件")
        for col, header in enumerate(REINS_HEADERS, 1):
            cell = ws_no.cell(row=1, column=col, value=header)
            cell.font = HEADER_FONT
            cell.fill = RED_FILL
            cell.alignment = HEADER_ALIGN
            cell.border = THIN_BORDER

        for i, row_data in enumerate(no_mr_rows):
            row = i + 2
            for col, header in enumerate(REINS_HEADERS, 1):
                cell = ws_no.cell(row=row, column=col, value=row_data.get(header, ''))
                cell.border = THIN_BORDER
                cell.alignment = Alignment(vertical="center")

        for i, w in enumerate(col_widths_reins[:len(REINS_HEADERS)], 1):
            ws_no.column_dimensions[get_column_letter(i)].width = w
        ws_no.freeze_panes = "A2"

        # ----- Sheet 4: 建物別平均㎡単価 -----
        groups = defaultdict(list)
        building_order = []
        seen_bldg = set()

        for row in range(2, ws_mr.max_row + 1):
            building = str(ws_mr.cell(row, REINS_HEADERS.index('建物名') + 1).value or '').strip()
            date_val = str(ws_mr.cell(row, len(REINS_HEADERS) + 1).value or '').strip()
            m2_price_str = str(ws_mr.cell(row, len(REINS_HEADERS) + 5).value or '').strip()

            if building and building not in seen_bldg:
                building_order.append(building)
                seen_bldg.add(building)

            if not date_val:
                continue
            m = re.search(r'(\d{4})[年/](\d{1,2})', date_val)
            if not m:
                continue
            year, month = int(m.group(1)), int(m.group(2))
            if year < MR_AVG_FROM_YEAR or (year == MR_AVG_FROM_YEAR and month < MR_AVG_FROM_MONTH):
                continue
            try:
                price = float(m2_price_str.replace(',', '').replace('万円', '').replace('万', ''))
                if price > 0:
                    groups[building].append(price)
            except:
                pass

        sheet_name = f"建物別平均㎡単価({MR_AVG_FROM_YEAR}.{MR_AVG_FROM_MONTH:02d}~)"
        ws_avg = wb.create_sheet(sheet_name)

        avg_headers = ["No.", "建物名", f"対象件数({MR_AVG_FROM_YEAR}/{MR_AVG_FROM_MONTH}~)", "平均㎡単価(万円)"]
        for col, h in enumerate(avg_headers, 1):
            cell = ws_avg.cell(row=1, column=col, value=h)
            cell.font = HEADER_FONT
            cell.fill = ORANGE_FILL
            cell.alignment = HEADER_ALIGN
            cell.border = THIN_BORDER

        no = 1
        for bldg in building_order:
            if bldg not in groups:
                continue
            vals = groups[bldg]
            avg = round(sum(vals) / len(vals), 2)
            row = no + 1
            ws_avg.cell(row=row, column=1, value=no).border = THIN_BORDER
            ws_avg.cell(row=row, column=1).alignment = CENTER_ALIGN
            ws_avg.cell(row=row, column=2, value=bldg).border = THIN_BORDER
            ws_avg.cell(row=row, column=3, value=len(vals)).border = THIN_BORDER
            ws_avg.cell(row=row, column=3).alignment = CENTER_ALIGN
            ws_avg.cell(row=row, column=4, value=avg).border = THIN_BORDER
            ws_avg.cell(row=row, column=4).alignment = CENTER_ALIGN
            no += 1

        ws_avg.column_dimensions['A'].width = 5
        ws_avg.column_dimensions['B'].width = 35
        ws_avg.column_dimensions['C'].width = 18
        ws_avg.column_dimensions['D'].width = 18
        ws_avg.freeze_panes = "A2"

        # ----- 建物別平均㎡単価 → REINS物件一覧 の MR平均㎡単価 に書き込み -----
        avg_map = {}
        for row in range(2, ws_avg.max_row + 1):
            bldg = str(ws_avg.cell(row, 2).value or '').strip()
            avg_val = ws_avg.cell(row, 4).value
            if bldg and avg_val is not None:
                avg_map[bldg] = avg_val

        mr_avg_col = REINS_HEADERS.index("MR平均㎡単価") + 1
        mr_dev_col = REINS_HEADERS.index("MR乖離率") + 1
        m2_col = REINS_HEADERS.index("㎡単価") + 1
        bldg_col = REINS_HEADERS.index("建物名") + 1

        for row in range(2, ws_reins.max_row + 1):
            bldg = str(ws_reins.cell(row, bldg_col).value or '').strip()
            if bldg in avg_map:
                mr_price = avg_map[bldg]
                ws_reins.cell(row=row, column=mr_avg_col, value=mr_price)
                # 计算 MR乖離率 = (㎡単価 - MR平均㎡単価) / MR平均㎡単価 × 100%
                m2_val = ws_reins.cell(row, m2_col).value
                if m2_val and mr_price:
                    try:
                        m2_price = float(str(m2_val).replace(',', '').replace('万円', '').replace('万', ''))
                        deviation = round((m2_price - mr_price) / mr_price * 100, 2)
                        ws_reins.cell(row=row, column=mr_dev_col, value=f"{deviation}%")
                    except:
                        pass

        print(f"  [MR平均㎡単価] {len(avg_map)} 栋匹配写入完成")

        # ----- REINS物件一覧 を MR乖離率 で昇順ソート（空は末尾） -----
        from copy import copy as cell_copy

        max_col = ws_reins.max_column
        rows_data = []
        for row in range(2, ws_reins.max_row + 1):
            values = []
            styles = []
            for col in range(1, max_col + 1):
                c = ws_reins.cell(row, col)
                values.append(c.value)
                styles.append({
                    'font': cell_copy(c.font), 'fill': cell_copy(c.fill),
                    'alignment': cell_copy(c.alignment), 'border': cell_copy(c.border),
                })
            # MR乖離率の数値を取得
            dev_val = values[mr_dev_col - 1]
            dev_num = None
            if dev_val and str(dev_val).replace('%', '').strip():
                try:
                    dev_num = float(str(dev_val).replace('%', '').strip())
                except:
                    pass
            rows_data.append((dev_num, values, styles))

        rows_with = [(d, v, s) for d, v, s in rows_data if d is not None]
        rows_without = [(d, v, s) for d, v, s in rows_data if d is None]
        rows_with.sort(key=lambda x: x[0])
        sorted_rows = rows_with + rows_without

        # 書き戻し
        for i, (_, values, styles) in enumerate(sorted_rows):
            row = i + 2
            for col in range(1, max_col + 1):
                cell = ws_reins.cell(row=row, column=col, value=values[col - 1])
                s = styles[col - 1]
                cell.font = s['font']
                cell.fill = s['fill']
                cell.alignment = s['alignment']
                cell.border = s['border']

        # No. 再採番
        for row in range(2, ws_reins.max_row + 1):
            ws_reins.cell(row=row, column=1, value=row - 1)

        print(f"  [MR乖離率] ソート完了（昇順、未匹配は末尾）")

        # ----- 保存 -----
        today = datetime.now().strftime("%Y%m%d")
        filepath = f"/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_{today}.xlsx"
        wb.save(filepath)

        print(f"\n✓ Excel 导出完成: {filepath}")
        print(f"  [REINS物件一覧] {len(reins_rows)} 条")
        print(f"  [REINS物件+MR販売履歴] {ws_mr.max_row - 1} 行")
        print(f"  [未検索物件] {len(no_mr_rows)} 件")
        print(f"  [建物別平均㎡単価] {no - 1} 栋")


if __name__ == "__main__":
    login_search_export()
