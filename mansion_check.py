import urllib.parse
import re
from playwright.sync_api import sync_playwright

MR_EMAIL = "yichun_ding@recika.jp"
MR_PASS = "Ango1234"

def check():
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

        # 直接访问パインクレスト信濃町页面
        page.goto("https://www.mansion-review.jp/mansion/595481.html", timeout=30000)
        page.wait_for_timeout(5000)

        # 販売履歴テーブルの行数と日付を確認
        result = page.evaluate("""
            () => {
                const tables = document.querySelectorAll('table');
                for (const t of tables) {
                    const headers = Array.from(t.querySelectorAll('th')).map(th => th.textContent.trim()).join('|');
                    if (headers.includes('販売年月') && headers.includes('坪単価')) {
                        const rows = [];
                        for (const r of t.querySelectorAll('tr')) {
                            const cells = r.querySelectorAll('td');
                            if (cells.length >= 2) {
                                rows.push(cells[1].textContent.trim());
                            }
                        }
                        // hiddenな行も含めてチェック
                        const allRows = t.querySelectorAll('tr');
                        let hiddenCount = 0;
                        for (const r of allRows) {
                            if (r.style.display === 'none' || r.classList.contains('hidden') || r.classList.contains('d-none')) {
                                hiddenCount++;
                            }
                        }
                        return { total: rows.length, dates: rows, hiddenRows: hiddenCount, totalAllRows: allRows.length };
                    }
                }
                return null;
            }
        """)
        print(f"販売履歴テーブル: {result}")

        # 「過去の販売履歴」リンクを探す
        past_link = page.locator('text=過去の販売履歴')
        print(f"\n「過去の販売履歴」要素数: {past_link.count()}")
        for i in range(past_link.count()):
            try:
                text = past_link.nth(i).text_content().strip()
                visible = past_link.nth(i).is_visible()
                tag = past_link.nth(i).evaluate("el => el.tagName")
                href = past_link.nth(i).evaluate("el => el.href || el.getAttribute('href') || ''")
                onclick = past_link.nth(i).evaluate("el => el.getAttribute('onclick') || ''")
                print(f"  [{i}]: tag={tag} text={text} visible={visible} href={href} onclick={onclick}")
            except:
                pass

        # クリックして展開を試みる
        for i in range(past_link.count()):
            if past_link.nth(i).is_visible():
                print(f"\n「過去の販売履歴」をクリック...")
                past_link.nth(i).click()
                page.wait_for_timeout(3000)
                break

        # 再度テーブルを確認
        result2 = page.evaluate("""
            () => {
                const tables = document.querySelectorAll('table');
                for (const t of tables) {
                    const headers = Array.from(t.querySelectorAll('th')).map(th => th.textContent.trim()).join('|');
                    if (headers.includes('販売年月') && headers.includes('坪単価')) {
                        const rows = [];
                        for (const r of t.querySelectorAll('tr')) {
                            const cells = r.querySelectorAll('td');
                            if (cells.length >= 2) {
                                rows.push(cells[1].textContent.trim());
                            }
                        }
                        return { total: rows.length, dates: rows };
                    }
                }
                // 2つ目のテーブルも探す
                const allTables = [];
                for (const t of tables) {
                    const hs = Array.from(t.querySelectorAll('th')).map(th => th.textContent.trim()).join('|');
                    if (hs.includes('販売年月') || hs.includes('販売価格')) {
                        const rows = [];
                        for (const r of t.querySelectorAll('tr')) {
                            const cells = r.querySelectorAll('td');
                            if (cells.length >= 2) {
                                rows.push(Array.from(cells).map(c => c.textContent.trim().substring(0, 20)));
                            }
                        }
                        allTables.push({ headers: hs.substring(0, 100), rowCount: rows.length, sample: rows.slice(0, 3) });
                    }
                }
                return { allTables };
            }
        """)
        print(f"\nクリック後: {result2}")

        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_history_check.png", full_page=True)

        browser.close()

if __name__ == "__main__":
    check()
