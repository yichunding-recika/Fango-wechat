import re
import urllib.parse
from openpyxl import load_workbook
from openpyxl.styles import Border, Side, Alignment
from playwright.sync_api import sync_playwright

MR_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'
REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'

MR_EMAIL = "yichun_ding@recika.jp"
MR_PASS = "Ango1234"

# 1) 从REINS文件获取レイズビル高田馬場的基础信息
wb_reins_src = load_workbook(REINS_PATH)
ws_reins_src = wb_reins_src.active
reins_headers = [ws_reins_src.cell(1, c).value for c in range(1, ws_reins_src.max_column + 1)]

# 找到建物名列（REINS文件中）
bldg_col_reins = reins_headers.index('建物名') + 1

reins_data = None
for row in range(2, ws_reins_src.max_row + 1):
    b = str(ws_reins_src.cell(row, bldg_col_reins).value or '').strip()
    if b == 'レイズビル高田馬場':
        # 读取原始REINS的20列数据（跳过MR履歴㎡単価和偏离率列）
        # MR文件的列是原始20列，需要从REINS文件中提取对应数据
        # REINS文件列: No,物件番号,物件種目,価格,専有面積,㎡単価,MR履歴㎡単価,偏离率,坪単価,所在地,建物名...
        # MR文件的前20列: No,物件番号,物件種目,価格,専有面積,㎡単価,坪単価,所在地,建物名,所在階,間取,用途地域,取引態様,取引状況,管理費,沿線駅,交通,築年月,商号,電話番号
        # 需要按MR文件的列顺序构建
        break

# 2) 重新从MR网站获取レイズビル高田馬場的販売履歴
print("レイズビル高田馬場のMR販売履歴を再取得中...")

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

    # 搜索
    building = "レイズビル高田馬場"
    search_url = f"https://www.mansion-review.jp/mansion/?mname={urllib.parse.quote(building)}&search=1&direct_search_mname=1&bunjo_type=0"
    page.goto(search_url, timeout=15000)
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)

    # 找物件链接
    mansion_links = page.locator('a[href$=".html"][href*="/mansion/"]')
    target_href = None
    for i in range(mansion_links.count()):
        href = mansion_links.nth(i).get_attribute('href') or ''
        if re.search(r'/mansion/\d+\.html', href):
            target_href = href if href.startswith('http') else f"https://www.mansion-review.jp{href}"
            break

    history = []
    if target_href:
        page.goto(target_href, timeout=15000)
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)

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

    browser.close()

print(f"取得: {len(history)}件")

# 3) MR文件に追加
wb_mr = load_workbook(MR_PATH)
ws_main = wb_mr.active
mr_headers = [ws_main.cell(1, c).value for c in range(1, ws_main.max_column + 1)]

# REINS原始文件からレイズビル高田馬場のデータを取得（MRファイルのフォーマットで）
# MRファイルの前20列はREINSの元の列順（MR履歴㎡単価と偏离率なし）
# REINS原始ファイルから読む
wb_orig = load_workbook('/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx')
ws_orig = wb_orig.active
orig_headers = [ws_orig.cell(1, c).value for c in range(1, ws_orig.max_column + 1)]
orig_bldg_col = orig_headers.index('建物名') + 1

# MRファイルのREINS列マッピング
mr_reins_headers = mr_headers[:20]  # 前20列

reins_row_data = None
for row in range(2, ws_orig.max_row + 1):
    b = str(ws_orig.cell(row, orig_bldg_col).value or '').strip()
    if b == 'レイズビル高田馬場':
        # REINS文件のデータをMRファイルの列順に合わせる
        data = {}
        for col in range(1, ws_orig.max_column + 1):
            data[orig_headers[col - 1]] = ws_orig.cell(row, col).value
        reins_row_data = data
        break

if not reins_row_data:
    print("REINS元データが見つかりません")
else:
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    if history:
        for h_item in history:
            out_row = ws_main.max_row + 1
            # REINS列（前20列）
            for col, h in enumerate(mr_reins_headers, 1):
                # MRファイルのヘッダー名でREINSデータを探す
                val = reins_row_data.get(h, '')
                cell = ws_main.cell(row=out_row, column=col, value=val)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center")

            # MR列（21-29）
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
                cell = ws_main.cell(row=out_row, column=21 + j, value=val)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center")
    else:
        print("MR履歴データなし")

    wb_mr.save(MR_PATH)

# 確認
wb_check = load_workbook(MR_PATH)
ws_check = wb_check.active
count = 0
for row in range(2, ws_check.max_row + 1):
    b = str(ws_check.cell(row, 9).value or '').strip()
    if b == 'レイズビル高田馬場':
        count += 1
print(f"\n確認: 主シートのレイズビル高田馬場 = {count}行")
print(f"主シート合計: {ws_check.max_row - 1}行")

ws_no = wb_check["未検索物件"]
print(f"未検索物件: {ws_no.max_row - 1}件")
