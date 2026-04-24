import os
import re
from datetime import datetime
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")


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

        # ===== 抓取数据 + 获取バルコニー方向（同时进行） =====
        all_data = []
        balcony_directions = []
        floor_counts = []
        page_num = 1
        total_count = 0

        while True:
            # 先抓取当前页的表格数据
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
            print(f"  第{page_num}页: {row_count} 条，获取バルコニー方向...")

            # 逐个打开詳細页面获取バルコニー方向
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

            # 检查是否有下一页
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

        print(f"✓ 共获取 {len(all_data)} 条数据")
        print(f"✓ バルコニー方向: {sum(1 for d in balcony_directions if d)}/{len(balcony_directions)} 有值")
        print(f"✓ 地上階層: {sum(1 for d in floor_counts if d)}/{len(floor_counts)} 有值")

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

        # 列映射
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
                if cell_index == -1:
                    # バルコニー方向（从詳細页面获取）
                    value = balcony_directions[row_idx - 2] if (row_idx - 2) < len(balcony_directions) else ""
                elif cell_index == -2:
                    # 地上階層（从詳細页面获取）
                    value = floor_counts[row_idx - 2] if (row_idx - 2) < len(floor_counts) else ""
                elif cell_index == -3:
                    # 築年数（从築年月计算）
                    chiku_nengetsu = item[23] if 23 < len(item) else ""
                    value = ""
                    if chiku_nengetsu:
                        m = re.search(r'(\d{4})', chiku_nengetsu)
                        if m:
                            built_year = int(m.group(1))
                            value = datetime.now().year - built_year
                else:
                    value = item[cell_index] if cell_index < len(item) else ""
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        # 调整列宽
        col_widths = [5, 16, 14, 14, 12, 12, 12, 28, 22, 8, 10, 8, 14, 10, 10, 10, 10, 18, 12, 18, 8, 20, 15]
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
