import time
from playwright.sync_api import sync_playwright

EMAIL = "yichun_ding@recika.jp"
PASSWORD = "Ango1234"

def debug():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.set_viewport_size({"width": 1280, "height": 900})

        page.goto("https://www.mansion-review.jp/")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)

        # 用JS直接填入登录表单并提交
        page.evaluate("""
            (credentials) => {
                const form = document.querySelector('#loginArea form');
                if (form) {
                    form.querySelector('input[name="mail"]').value = credentials.email;
                    form.querySelector('input[name="login_password"]').value = credentials.password;
                    form.submit();
                }
            }
        """, {"email": EMAIL, "password": PASSWORD})

        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        print(f"登录后URL: {page.url}")

        # 搜索测试
        test_building = "パインクレスト信濃町"
        page.goto(f"https://www.mansion-review.jp/search/?word={test_building}")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_mr_search.png", full_page=True)
        print(f"搜索結果URL: {page.url}")

        # 找搜索结果中的物件链接
        mansion_links = page.locator('a[href*="/mansion/"]')
        print(f"\n物件リンク数: {mansion_links.count()}")
        for i in range(min(mansion_links.count(), 10)):
            try:
                href = mansion_links.nth(i).get_attribute('href')
                text = mansion_links.nth(i).text_content().strip()[:60]
                if text:
                    print(f"  [{i}]: {text} -> {href}")
            except:
                pass

        # 点击第一个物件链接看看販売履歴
        if mansion_links.count() > 0:
            first_link = mansion_links.first.get_attribute('href')
            print(f"\n访问物件页面: {first_link}")
            page.goto(f"https://www.mansion-review.jp{first_link}" if first_link.startswith('/') else first_link)
            page.wait_for_load_state("networkidle")
            page.wait_for_timeout(3000)

            # 找販売履歴
            history_link = page.locator('a:has-text("販売履歴"), a:has-text("売出履歴")')
            print(f"販売履歴リンク数: {history_link.count()}")
            for i in range(history_link.count()):
                href = history_link.nth(i).get_attribute('href')
                text = history_link.nth(i).text_content().strip()
                print(f"  [{i}]: {text} -> {href}")

            if history_link.count() > 0:
                history_link.first.click()
                page.wait_for_load_state("networkidle")
                page.wait_for_timeout(3000)
                page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_mr_history.png", full_page=True)
                print(f"販売履歴URL: {page.url}")

                # 获取販売履歴表的内容
                history_data = page.evaluate("""
                    () => {
                        const tables = document.querySelectorAll('table');
                        const results = [];
                        for (const t of tables) {
                            const rows = t.querySelectorAll('tr');
                            const tableData = [];
                            for (const r of rows) {
                                const cells = r.querySelectorAll('td, th');
                                tableData.push(Array.from(cells).map(c => c.textContent.trim()));
                            }
                            if (tableData.length > 0) results.push(tableData);
                        }
                        return results;
                    }
                """)
                for tidx, table in enumerate(history_data):
                    print(f"\nテーブル[{tidx}] ({len(table)}行):")
                    for row in table[:10]:
                        print(f"  {row}")
            else:
                # 販売履歴タブをページ内で探す
                page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_mr_mansion.png", full_page=True)
                print("販売履歴リンクが見つかりません。ページ内を確認します。")

                # ページ内のテキスト検索
                all_text = page.locator('text=販売').all_text_contents()
                print(f"'販売'を含むテキスト: {all_text[:10]}")

        browser.close()

if __name__ == "__main__":
    debug()
