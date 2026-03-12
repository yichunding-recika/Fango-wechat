import os
from datetime import datetime
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")

def login_search_export():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()

        # ===== 登录 =====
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
        print("✓ 登录成功")

        # ===== 进入売買物件検索 =====
        page.locator('text=売買 物件検索').first.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        # ===== 填写条件 =====
        page.locator('label:has-text("在庫")').first.click()
        page.wait_for_timeout(300)

        shubetsu_select = page.locator('span:has-text("物件種別１")').first.locator('..').locator('..').locator('select').first
        shubetsu_select.select_option(value="03")
        page.wait_for_timeout(500)

        page.locator('label:has-text("所有権のみ")').first.click()
        page.wait_for_timeout(300)

        todofuken_input = page.locator('span:has-text("都道府県名")').first.locator('../..').locator('input.p-textbox-input').first
        todofuken_input.click()
        todofuken_input.fill('東京都')
        todofuken_input.dispatch_event('change')
        page.wait_for_timeout(500)

        shozaichi_input = page.locator('span:has-text("所在地名１")').first.locator('../..').locator('input.p-textbox-input').first
        shozaichi_input.click()
        shozaichi_input.fill('新宿区')
        shozaichi_input.dispatch_event('change')
        page.wait_for_timeout(500)

        senyuu_input = page.locator('span:has-text("専有面積")').first.locator('../..').locator('input.p-textbox-input').first
        senyuu_input.click()
        senyuu_input.fill('30')
        senyuu_input.dispatch_event('change')
        page.wait_for_timeout(300)

        touroku_section = page.locator('span:has-text("登録年月日")').first.locator('../../..')
        touroku_section.locator('label:has-text("当日")').click()
        page.wait_for_timeout(300)

        henkou_section = page.locator('span:has-text("変更年月日")').first.locator('../../..')
        henkou_section.locator('label:has-text("当日")').click()
        page.wait_for_timeout(300)

        search_btn = page.locator('button:has-text("検索")').last
        search_btn.scroll_into_view_if_needed()
        page.wait_for_timeout(500)
        search_btn.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(5000)
        print("✓ 搜索完成")

        # ===== 抓取所有页面数据 =====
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
            print(f"  本页获取 {len(data)} 条")

            # 检查是否有下一页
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

        print(f"✓ 共获取 {len(all_data)} 条数据")

        # ===== 导出Excel =====
        wb = Workbook()
        ws = wb.active
        ws.title = "売買物件検索結果"

        # 样式
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="4A7A3D", end_color="4A7A3D", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )

        # 列映射: cell index -> (列名, Excel列号)
        # cell[0]=No, cell[3]=物件番号, cell[4]=物件種目, cell[5]=専有面積,
        # cell[6]=所在地, cell[7]=取引態様, cell[8]=価格, cell[9]=用途地域,
        # cell[10]=㎡単価, cell[11]=建物名, cell[12]=所在階, cell[13]=間取,
        # cell[14]=取引状況, cell[15]=管理費, cell[17]=坪単価,
        # cell[18]=沿線駅, cell[19]=交通, cell[21]=商号(業者名),
        # cell[23]=築年月, cell[25]=電話番号
        column_map = [
            (0, "No."),
            (3, "物件番号"),
            (4, "物件種目"),
            (8, "価格"),
            (5, "専有面積"),
            (10, "㎡単価"),
            (17, "坪単価"),
            (6, "所在地"),
            (11, "建物名"),
            (12, "所在階"),
            (13, "間取"),
            (9, "用途地域"),
            (7, "取引態様"),
            (14, "取引状況"),
            (15, "管理費"),
            (18, "沿線駅"),
            (19, "交通"),
            (23, "築年月"),
            (21, "商号（業者名）"),
            (25, "電話番号"),
        ]

        headers = [name for _, name in column_map]

        # 写表头
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border

        # 写数据
        for row_idx, item in enumerate(all_data, 2):
            for col_idx, (cell_index, _) in enumerate(column_map, 1):
                value = item[cell_index] if cell_index < len(item) else ""
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        # 调整列宽
        col_widths = [5, 16, 14, 14, 12, 12, 12, 28, 22, 8, 8, 10, 10, 10, 10, 18, 12, 18, 20, 15]
        for i, width in enumerate(col_widths, 1):
            col_letter = chr(64 + i) if i <= 26 else 'A' + chr(64 + i - 26)
            ws.column_dimensions[col_letter].width = width

        # 冻结首行
        ws.freeze_panes = "A2"

        # 保存
        today = datetime.now().strftime("%Y%m%d")
        filepath = f"/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_{today}.xlsx"
        wb.save(filepath)
        print(f"✓ Excel导出完成: {filepath}")

        browser.close()

if __name__ == "__main__":
    login_search_export()
