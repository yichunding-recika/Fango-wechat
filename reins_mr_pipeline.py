"""
REINS + マンションレビュー 物件分析パイプライン

使用方法:
    python reins_mr_pipeline.py

設定変更:
    下記の CONFIG を編集してください。
    特に「所在地」を変更する場合は todofuken / shozaichi を変更してください。

処理フロー:
    1. REINS にログイン → 条件検索 → 結果を Excel に出力
    2. マンションレビュー にログイン → 各建物の販売履歴を取得 → Excel に出力
    3. 2025/10 以降の平均㎡単価を建物別に計算
    4. REINS Excel に MR履歴㎡単価・偏離率を追加し、偏離率でソート
"""

import os
import re
import urllib.parse
from datetime import datetime
from collections import defaultdict, OrderedDict

from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

# ============================================================
# 設定 (CONFIG) — ここを変更してください
# ============================================================
CONFIG = {
    # REINS ログイン情報（.env から読み込み）
    "reins_username": os.getenv("REINS_USERNAME"),
    "reins_password": os.getenv("REINS_PASSWORD"),

    # マンションレビュー ログイン情報
    "mr_email": "yichun_ding@recika.jp",
    "mr_password": "Ango1234",

    # ===== 検索条件（変更可能） =====
    "taisho_kubun": "在庫",            # 対象区分
    "bukken_shubetsu": "03",           # 物件種別１ ("03" = 売マンション)
    "tochi_kenri": "所有権のみ",        # 土地権利
    "todofuken": "東京都",             # ★ 都道府県名（変更可能）
    "shozaichi": "新宿区",             # ★ 所在地名１（変更可能）※ 全域検索
    "senyuu_menseki_min": "30",        # 専有面積（㎡以上）
    "touroku_date": "当日",            # 登録年月日
    "henkou_date": "当日",             # 変更年月日

    # MR平均㎡単価の起算年月
    "mr_avg_from_year": 2025,
    "mr_avg_from_month": 10,

    # 出力パス
    "output_dir": "/Users/yichunding/Desktop/Fango-wechat",

    # ブラウザ設定
    "headless": False,
    "viewport_width": 1280,
    "viewport_height": 900,
}

# ============================================================
# スタイル定義
# ============================================================
THIN_BORDER = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
GREEN_FILL = PatternFill(start_color="4A7A3D", end_color="4A7A3D", fill_type="solid")
BLUE_FILL = PatternFill(start_color="2E6DA4", end_color="2E6DA4", fill_type="solid")
ORANGE_FILL = PatternFill(start_color="E67E22", end_color="E67E22", fill_type="solid")
RED_FILL = PatternFill(start_color="C0392B", end_color="C0392B", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=10)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center")

# REINS 列マッピング: (セルindex, 列名)
REINS_COLUMN_MAP = [
    (0, "No."), (3, "物件番号"), (4, "物件種目"), (8, "価格"),
    (5, "専有面積"), (10, "㎡単価"), (17, "坪単価"), (6, "所在地"),
    (11, "建物名"), (12, "所在階"), (13, "間取"), (9, "用途地域"),
    (7, "取引態様"), (14, "取引状況"), (15, "管理費"), (18, "沿線駅"),
    (19, "交通"), (23, "築年月"), (21, "商号（業者名）"), (25, "電話番号"),
]
REINS_HEADERS = [name for _, name in REINS_COLUMN_MAP]

# MR 販売履歴列名
MR_HEADERS = [
    "MR販売年月", "MR販売終了", "MR販売価格(万円)", "MR坪単価(万円)",
    "MR㎡単価(万円)", "MR所在階", "MR間取り", "MR専有面積(㎡)", "MR向き",
]


# ============================================================
# STEP 1: REINS ログイン → 検索 → Excel 出力
# ============================================================
def step1_reins_export(page):
    """REINS にログインし、条件検索して結果を Excel に出力する"""
    c = CONFIG

    # --- ログイン ---
    page.goto("https://system.reins.jp/login/main/KG/GKG001200")
    page.wait_for_load_state("networkidle")

    username_input = page.locator('input[type="text"]').first
    username_input.wait_for(timeout=15000)
    username_input.click()
    username_input.type(c["reins_username"], delay=50)

    password_input = page.locator('input[type="password"]').first
    password_input.click()
    password_input.type(c["reins_password"], delay=50)

    page.locator('label:has-text("遵守します")').click()
    page.wait_for_timeout(1000)
    page.locator('button:has-text("ログイン")').first.click()
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(3000)
    print("✓ REINS ログイン成功")

    # --- 売買物件検索 ---
    page.locator('text=売買 物件検索').first.click()
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(3000)

    # 対象区分
    page.locator(f'label:has-text("{c["taisho_kubun"]}")').first.click()
    page.wait_for_timeout(300)

    # 物件種別１
    shubetsu = page.locator('span:has-text("物件種別１")').first.locator('..').locator('..').locator('select').first
    shubetsu.select_option(value=c["bukken_shubetsu"])
    page.wait_for_timeout(500)

    # 土地権利
    page.locator(f'label:has-text("{c["tochi_kenri"]}")').first.click()
    page.wait_for_timeout(300)

    # 都道府県名
    todofuken_input = page.locator('span:has-text("都道府県名")').first.locator('../..').locator('input.p-textbox-input').first
    todofuken_input.click()
    todofuken_input.fill(c["todofuken"])
    todofuken_input.dispatch_event('change')
    page.wait_for_timeout(500)

    # 所在地名１
    shozaichi_input = page.locator('span:has-text("所在地名１")').first.locator('../..').locator('input.p-textbox-input').first
    shozaichi_input.click()
    shozaichi_input.fill(c["shozaichi"])
    shozaichi_input.dispatch_event('change')
    page.wait_for_timeout(500)

    # 専有面積
    senyuu_input = page.locator('span:has-text("専有面積")').first.locator('../..').locator('input.p-textbox-input').first
    senyuu_input.click()
    senyuu_input.fill(c["senyuu_menseki_min"])
    senyuu_input.dispatch_event('change')
    page.wait_for_timeout(300)

    # 登録年月日
    touroku = page.locator('span:has-text("登録年月日")').first.locator('../../..')
    touroku.locator(f'label:has-text("{c["touroku_date"]}")').click()
    page.wait_for_timeout(300)

    # 変更年月日
    henkou = page.locator('span:has-text("変更年月日")').first.locator('../../..')
    henkou.locator(f'label:has-text("{c["henkou_date"]}")').click()
    page.wait_for_timeout(300)

    # 検索実行
    search_btn = page.locator('button:has-text("検索")').last
    search_btn.scroll_into_view_if_needed()
    page.wait_for_timeout(500)
    search_btn.click()
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(5000)
    print("✓ REINS 検索完了")

    # --- 全ページデータ取得 ---
    all_data = []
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
        print(f"  本ページ: {len(data)} 件")

        next_btn = page.locator('button:has-text(">"), a:has-text("次"), button:has-text("次")')
        if next_btn.count() > 0 and next_btn.first.is_enabled():
            try:
                next_btn.first.click()
                page.wait_for_load_state("networkidle")
                page.wait_for_timeout(3000)
            except Exception:
                break
        else:
            break

    print(f"✓ REINS 合計 {len(all_data)} 件取得")

    # --- Excel 出力 ---
    wb = Workbook()
    ws = wb.active
    ws.title = "売買物件検索結果"

    for col, header in enumerate(REINS_HEADERS, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = HEADER_FONT
        cell.fill = GREEN_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER

    for row_idx, item in enumerate(all_data, 2):
        for col_idx, (cell_index, _) in enumerate(REINS_COLUMN_MAP, 1):
            value = item[cell_index] if cell_index < len(item) else ""
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    # 列幅自動調整
    for col in range(1, len(REINS_HEADERS) + 1):
        max_len = 0
        for row in range(1, min(ws.max_row + 1, 100)):
            val = ws.cell(row, col).value
            if val:
                length = sum(2 if ord(ch) > 127 else 1 for ch in str(val))
                max_len = max(max_len, length)
        ws.column_dimensions[get_column_letter(col)].width = min(max(max_len + 2, 8), 40)

    ws.freeze_panes = "A2"

    today = datetime.now().strftime("%Y%m%d")
    reins_path = os.path.join(c["output_dir"], f"REINS_売買物件_{today}.xlsx")
    wb.save(reins_path)
    print(f"✓ REINS Excel 出力完了: {reins_path}")

    return reins_path, all_data


# ============================================================
# STEP 2: マンションレビュー 販売履歴取得
# ============================================================
def mr_login(page):
    """マンションレビューにログインする"""
    c = CONFIG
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
    """, {"email": c["mr_email"], "password": c["mr_password"]})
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

    # 物件リンクを探す (/mansion/数字.html)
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


def step2_mr_export(reins_path):
    """REINS Excel を読み込み、各建物の MR 販売履歴を取得して新 Excel に出力する"""
    c = CONFIG

    # REINS Excel 読み込み
    wb_src = load_workbook(reins_path)
    ws_src = wb_src.active

    properties = []
    for row in range(2, ws_src.max_row + 1):
        prop = {}
        for col in range(1, len(REINS_HEADERS) + 1):
            prop[ws_src.cell(1, col).value] = ws_src.cell(row, col).value
        properties.append(prop)

    # 建物名ごとにグループ化
    buildings = OrderedDict()
    for idx, prop in enumerate(properties):
        bldg = (prop.get('建物名') or '').strip()
        if bldg:
            if bldg not in buildings:
                buildings[bldg] = []
            buildings[bldg].append(idx)

    print(f"\n合計 {len(properties)} 件, {len(buildings)} 建物")

    # MR ログイン → 各建物の販売履歴取得
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=c["headless"])
        page = browser.new_page()
        page.set_viewport_size({"width": c["viewport_width"], "height": c["viewport_height"]})

        mr_login(page)

        all_history = {}
        for idx, bldg_name in enumerate(buildings.keys()):
            print(f"  [{idx+1}/{len(buildings)}] {bldg_name}...", end=" ")
            try:
                history = get_sales_history(page, bldg_name)
                all_history[bldg_name] = history
                print(f"→ {len(history)} 件")
            except Exception as e:
                print(f"→ エラー: {str(e)[:50]}")
                all_history[bldg_name] = []

        browser.close()

    # --- MR Excel 作成 ---
    all_headers = REINS_HEADERS + MR_HEADERS

    wb = Workbook()
    ws = wb.active
    ws.title = "REINS物件+MR販売履歴"

    # ヘッダー
    for col, header in enumerate(all_headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = HEADER_FONT
        cell.fill = GREEN_FILL if col <= len(REINS_HEADERS) else BLUE_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER

    # データ書き込み（MR データありの物件のみ主シートへ）
    out_row = 2
    no_mr_properties = []  # MR データなしの物件

    for prop in properties:
        bldg = (prop.get('建物名') or '').strip()
        history = all_history.get(bldg, [])

        if not history:
            no_mr_properties.append(prop)
        else:
            for h_item in history:
                for col, h in enumerate(REINS_HEADERS, 1):
                    cell = ws.cell(row=out_row, column=col, value=prop.get(h, ''))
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
                    cell = ws.cell(row=out_row, column=len(REINS_HEADERS) + 1 + j, value=val)
                    cell.border = THIN_BORDER
                    cell.alignment = Alignment(vertical="center")
                out_row += 1

    # 列幅
    col_widths = [5, 16, 12, 12, 10, 10, 10, 25, 22, 8, 8, 8, 8, 8, 10, 18, 10, 16, 20, 14,
                  12, 12, 14, 12, 12, 10, 10, 12, 8]
    for i, w in enumerate(col_widths[:len(all_headers)], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    # --- 未検索物件シート ---
    ws_no = wb.create_sheet("未検索物件")
    for col in range(1, len(REINS_HEADERS) + 1):
        cell = ws_no.cell(row=1, column=col, value=REINS_HEADERS[col - 1])
        cell.font = HEADER_FONT
        cell.fill = RED_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER

    for i, prop in enumerate(no_mr_properties):
        row = i + 2
        for col, h in enumerate(REINS_HEADERS, 1):
            cell = ws_no.cell(row=row, column=col, value=prop.get(h, ''))
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")

    for i, w in enumerate(col_widths[:len(REINS_HEADERS)], 1):
        ws_no.column_dimensions[get_column_letter(i)].width = w
    ws_no.freeze_panes = "A2"

    # --- 建物別平均㎡単価シート ---
    from_year = c["mr_avg_from_year"]
    from_month = c["mr_avg_from_month"]

    groups = defaultdict(list)
    building_order = []
    seen_bldg = set()

    for row in range(2, ws.max_row + 1):
        building = str(ws.cell(row, 9).value or '').strip()
        date_val = str(ws.cell(row, len(REINS_HEADERS) + 1).value or '').strip()  # MR販売年月
        m2_price_str = str(ws.cell(row, len(REINS_HEADERS) + 5).value or '').strip()  # MR㎡単価

        if building and building not in seen_bldg:
            building_order.append(building)
            seen_bldg.add(building)

        if not date_val:
            continue
        m = re.search(r'(\d{4})[年/](\d{1,2})', date_val)
        if not m:
            continue
        year, month = int(m.group(1)), int(m.group(2))
        if year < from_year or (year == from_year and month < from_month):
            continue
        try:
            price = float(m2_price_str.replace(',', '').replace('万円', '').replace('万', ''))
            if price > 0:
                groups[building].append(price)
        except:
            pass

    sheet_name = f"建物別平均㎡単価({from_year}.{from_month:02d}~)"
    ws_avg = wb.create_sheet(sheet_name)

    avg_headers = ["No.", "建物名", f"対象件数({from_year}/{from_month}~)", "平均㎡単価(万円)"]
    for col, h in enumerate(avg_headers, 1):
        cell = ws_avg.cell(row=1, column=col, value=h)
        cell.font = HEADER_FONT
        cell.fill = ORANGE_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER

    no = 1
    avg_map = {}
    for bldg in building_order:
        if bldg not in groups:
            continue
        vals = groups[bldg]
        avg = round(sum(vals) / len(vals), 2)
        avg_map[bldg] = avg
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

    today = datetime.now().strftime("%Y%m%d")
    mr_path = os.path.join(c["output_dir"], f"REINS_売買物件_{today}_MR.xlsx")
    wb.save(mr_path)

    print(f"\n✓ MR Excel 出力完了: {mr_path}")
    print(f"  主シート: {ws.max_row - 1} 行")
    print(f"  未検索物件: {len(no_mr_properties)} 件")
    print(f"  建物別平均: {len(avg_map)} 建物")

    return mr_path, avg_map


# ============================================================
# STEP 3: REINS Excel に MR 履歴㎡単価・偏離率を追加
# ============================================================
def step3_enhance_reins(reins_path, avg_map):
    """REINS Excel に MR履歴㎡単価・偏離率列を追加し、偏離率でソートする"""

    wb = load_workbook(reins_path)
    ws = wb.active

    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    m2_col = headers.index('㎡単価') + 1

    # --- MR履歴㎡単価 列を挿入（㎡単価の右隣） ---
    insert_mr = m2_col + 1
    ws.insert_cols(insert_mr)

    cell = ws.cell(row=1, column=insert_mr, value="MR履歴㎡単価(万円)")
    cell.font = HEADER_FONT
    cell.fill = BLUE_FILL
    cell.alignment = HEADER_ALIGN
    cell.border = THIN_BORDER

    # 建物名列の位置（挿入で右にずれる）
    building_col = headers.index('建物名') + 1
    if building_col >= insert_mr:
        building_col += 1

    # MR値を書き込み
    for row in range(2, ws.max_row + 1):
        building = str(ws.cell(row, building_col).value or '').strip()
        cell = ws.cell(row=row, column=insert_mr)
        cell.border = THIN_BORDER
        cell.alignment = CENTER_ALIGN
        if building in avg_map:
            cell.value = avg_map[building]

    ws.column_dimensions[get_column_letter(insert_mr)].width = 18

    # --- 偏離率 列を挿入（MR履歴㎡単価の右隣） ---
    insert_dev = insert_mr + 1
    ws.insert_cols(insert_dev)

    cell = ws.cell(row=1, column=insert_dev, value="偏离率")
    cell.font = HEADER_FONT
    cell.fill = BLUE_FILL
    cell.alignment = HEADER_ALIGN
    cell.border = THIN_BORDER

    # 偏離率を計算
    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=insert_dev)
        cell.border = THIN_BORDER
        cell.alignment = CENTER_ALIGN

        mr_val = ws.cell(row, insert_mr).value
        m2_val = ws.cell(row, m2_col).value

        if mr_val is None or m2_val is None:
            continue
        try:
            mr_price = float(str(mr_val).replace(',', ''))
            m2_price = float(str(m2_val).replace(',', '').replace('万円', '').replace('万', ''))
            if mr_price > 0:
                deviation = round((m2_price - mr_price) / mr_price * 100, 2)
                cell.value = f"{deviation}%"
        except:
            pass

    ws.column_dimensions[get_column_letter(insert_dev)].width = 12

    # --- 偏離率でソート ---
    from copy import copy

    max_col = ws.max_column
    rows_data = []
    for row in range(2, ws.max_row + 1):
        data = []
        styles = []
        for col in range(1, max_col + 1):
            c = ws.cell(row, col)
            data.append(c.value)
            styles.append({
                'font': copy(c.font), 'fill': copy(c.fill),
                'alignment': copy(c.alignment), 'border': copy(c.border),
            })

        dev_val = data[insert_dev - 1]
        dev_num = None
        if dev_val and str(dev_val).replace('%', '').strip():
            try:
                dev_num = float(str(dev_val).replace('%', '').strip())
            except:
                pass
        rows_data.append((dev_num, data, styles))

    rows_with = [(d, data, styles) for d, data, styles in rows_data if d is not None]
    rows_without = [(d, data, styles) for d, data, styles in rows_data if d is None]
    rows_with.sort(key=lambda x: x[0])
    sorted_rows = rows_with + rows_without

    # 書き戻し
    for row in range(ws.max_row, 1, -1):
        ws.delete_rows(row)

    for i, (_, data, styles) in enumerate(sorted_rows):
        row = i + 2
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col, value=data[col - 1])
            s = styles[col - 1]
            cell.font = s['font']
            cell.fill = s['fill']
            cell.alignment = s['alignment']
            cell.border = s['border']

    # --- No. を再採番 ---
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=1, value=row - 1)

    # --- MR値と偏離率を建物名ベースで再マッチ（ソート後のずれ防止） ---
    updated_headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    final_building_col = updated_headers.index('建物名') + 1
    final_mr_col = updated_headers.index('MR履歴㎡単価(万円)') + 1
    final_dev_col = updated_headers.index('偏离率') + 1
    final_m2_col = updated_headers.index('㎡単価') + 1

    for row in range(2, ws.max_row + 1):
        building = str(ws.cell(row, final_building_col).value or '').strip()
        mr_cell = ws.cell(row=row, column=final_mr_col)
        dev_cell = ws.cell(row=row, column=final_dev_col)

        if building in avg_map:
            mr_cell.value = avg_map[building]
            m2_val = ws.cell(row, final_m2_col).value
            try:
                m2_price = float(str(m2_val).replace(',', '').replace('万円', '').replace('万', ''))
                deviation = round((m2_price - avg_map[building]) / avg_map[building] * 100, 2)
                dev_cell.value = f"{deviation}%"
            except:
                dev_cell.value = None
        else:
            mr_cell.value = None
            dev_cell.value = None

    wb.save(reins_path)
    print(f"\n✓ REINS Excel 更新完了: {reins_path}")
    print(f"  MR履歴㎡単価 + 偏離率 列追加")
    print(f"  偏離率でソート済み + No. 再採番")


# ============================================================
# メイン実行
# ============================================================
def main():
    c = CONFIG

    print("=" * 60)
    print("REINS + マンションレビュー 物件分析パイプライン")
    print("=" * 60)
    print(f"  所在地: {c['todofuken']} {c['shozaichi']}")
    print(f"  専有面積: {c['senyuu_menseki_min']}㎡以上")
    print(f"  MR平均起算: {c['mr_avg_from_year']}年{c['mr_avg_from_month']}月〜")
    print("=" * 60)

    # STEP 1: REINS
    print("\n【STEP 1】REINS 検索 → Excel 出力")
    print("-" * 40)
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=c["headless"])
        page = browser.new_page()
        page.set_viewport_size({"width": c["viewport_width"], "height": c["viewport_height"]})
        reins_path, _ = step1_reins_export(page)
        browser.close()

    # STEP 2: マンションレビュー
    print("\n【STEP 2】マンションレビュー 販売履歴取得 → Excel 出力")
    print("-" * 40)
    mr_path, avg_map = step2_mr_export(reins_path)

    # STEP 3: REINS Excel 強化
    print("\n【STEP 3】REINS Excel に MR データ追加・偏離率ソート")
    print("-" * 40)
    step3_enhance_reins(reins_path, avg_map)

    print("\n" + "=" * 60)
    print("✓ 全処理完了!")
    print(f"  REINS Excel: {reins_path}")
    print(f"  MR Excel:    {mr_path}")
    print("=" * 60)


if __name__ == "__main__":
    main()
