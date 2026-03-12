import time
import urllib.parse
import re
from playwright.sync_api import sync_playwright

EMAIL = "yichun_ding@recika.jp"
PASSWORD = "Ango1234"

def debug():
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
        """, {"email": EMAIL, "password": PASSWORD})
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        # 搜索物件
        building = "パインクレスト信濃町"
        search_url = f"https://www.mansion-review.jp/mansion/?mname={urllib.parse.quote(building)}&search=1&direct_search_mname=1&bunjo_type=0"
        page.goto(search_url)
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        # 找物件链接
        mansion_link = page.locator('a[href$=".html"][href*="/mansion/"]')
        found = False
        for i in range(mansion_link.count()):
            href = mansion_link.nth(i).get_attribute('href') or ''
            if re.search(r'/mansion/\d+\.html', href):
                page.goto(href if href.startswith('http') else f"https://www.mansion-review.jp{href}")
                found = True
                break

        if not found:
            print("物件が見つかりません")
            browser.close()
            return

        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        print(f"物件ページ: {page.url}")

        # 「販売価格履歴を見る」をクリックしてスクロール
        history_btn = page.locator('a:has-text("販売価格履歴を見る")')
        if history_btn.count() > 0:
            for i in range(history_btn.count()):
                if history_btn.nth(i).is_visible():
                    history_btn.nth(i).click()
                    break
        page.wait_for_timeout(2000)

        # 「過去の販売履歴」セクションのデータを取得
        history_data = page.evaluate("""
            () => {
                // 販売履歴のテーブルを探す
                const results = [];

                // js_sale_souba_chart_link 付近のテーブルを探す
                const tables = document.querySelectorAll('table');
                for (const t of tables) {
                    const headers = Array.from(t.querySelectorAll('th')).map(th => th.textContent.trim());
                    // 販売価格、坪単価、㎡単価を含むテーブルを探す
                    const headerText = headers.join(' ');
                    if (headerText.includes('販売価格') || headerText.includes('坪単価') || headerText.includes('㎡単価') || headerText.includes('掲載')) {
                        const rows = t.querySelectorAll('tr');
                        const tableData = [];
                        for (const r of rows) {
                            const cells = r.querySelectorAll('td, th');
                            tableData.push(Array.from(cells).map(c => c.textContent.trim()));
                        }
                        results.push({ headers: headerText, data: tableData });
                    }
                }

                // div構造の履歴も探す
                const historyBlocks = document.querySelectorAll('[id*="sale"], [class*="sale_history"], [class*="saleHistory"]');
                for (const block of historyBlocks) {
                    results.push({
                        id: block.id,
                        class: block.className,
                        text: block.innerText.substring(0, 2000)
                    });
                }

                // 販売履歴リンク周辺のテキストも取得
                const saleLink = document.querySelector('a[href*="js_sale_souba_chart_link"]');
                if (saleLink) {
                    let parent = saleLink;
                    for (let i = 0; i < 10; i++) {
                        parent = parent.parentElement;
                        if (parent && parent.innerHTML.length > 5000) break;
                    }
                    if (parent) {
                        // そのセクション内のテーブル
                        const secTables = parent.querySelectorAll('table');
                        for (const t of secTables) {
                            const rows = t.querySelectorAll('tr');
                            const tableData = [];
                            for (const r of rows) {
                                const cells = r.querySelectorAll('td, th');
                                tableData.push(Array.from(cells).map(c => c.textContent.trim()));
                            }
                            if (tableData.length > 1) {
                                results.push({ source: 'saleSection', data: tableData });
                            }
                        }
                    }
                }

                return results;
            }
        """)

        import json
        print(json.dumps(history_data, ensure_ascii=False, indent=2)[:3000])

        # 截图販売履歴部分
        el = page.locator('#js_sale_souba_chart_link, [id*="saleHistory"]').first
        try:
            el.scroll_into_view_if_needed()
            page.wait_for_timeout(1000)
            page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_mr_history.png")
        except:
            pass

        browser.close()

if __name__ == "__main__":
    debug()
