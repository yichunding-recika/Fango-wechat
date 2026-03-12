import os
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")

def debug():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()

        # 登录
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

        # 进入売買物件検索
        page.locator('text=売買 物件検索').first.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        # 填写条件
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

        # 分析结果页面结构
        # 获取表格HTML
        result_html = page.evaluate("""
            () => {
                // 找到结果表格
                const tables = document.querySelectorAll('table');
                const results = [];
                for (const t of tables) {
                    results.push({
                        class: t.className,
                        rows: t.rows.length,
                        html: t.outerHTML.substring(0, 3000)
                    });
                }
                return JSON.stringify(results, null, 2);
            }
        """)
        with open("/Users/yichunding/Desktop/Fango-wechat/result_tables.txt", "w") as f:
            f.write(result_html)

        # 也尝试获取每个物件的数据
        items_data = page.evaluate("""
            () => {
                // 尝试找物件行
                const rows = document.querySelectorAll('tr');
                const data = [];
                for (const row of rows) {
                    const cells = row.querySelectorAll('td, th');
                    if (cells.length > 0) {
                        const cellTexts = Array.from(cells).map(c => c.textContent.trim().replace(/\\s+/g, ' '));
                        data.push(cellTexts);
                    }
                }
                return JSON.stringify(data, null, 2);
            }
        """)
        with open("/Users/yichunding/Desktop/Fango-wechat/result_data.txt", "w") as f:
            f.write(items_data)

        print(f"表格数据已保存")
        print(f"当前URL: {page.url}")

        # 检查分页
        pagination = page.locator('text=次へ, text=次ページ, a:has-text("2"), button:has-text(">")')
        print(f"分页元素数量: {pagination.count()}")

        browser.close()

if __name__ == "__main__":
    debug()
