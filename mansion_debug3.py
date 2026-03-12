import time
import urllib.parse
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
        print("登录完成")

        # 用mname搜索
        building = "パインクレスト信濃町"
        search_url = f"https://www.mansion-review.jp/mansion/?mname={urllib.parse.quote(building)}&search=1&direct_search_mname=1&bunjo_type=0"
        page.goto(search_url)
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_mr_search3.png", full_page=True)
        print(f"搜索URL: {page.url}")

        # 找物件链接 - 匹配/mansion/数字.html
        import re
        mansion_links = page.locator('a[href*="/mansion/"]')
        for i in range(mansion_links.count()):
            try:
                href = mansion_links.nth(i).get_attribute('href') or ''
                text = mansion_links.nth(i).text_content().strip()[:80]
                if re.search(r'/mansion/\d+\.html', href):
                    print(f"  物件: {text} -> {href}")
            except:
                pass

        # 进入第一个物件页面
        first_mansion = page.locator('a[href*="/mansion/"][href$=".html"]').first
        href = first_mansion.get_attribute('href')
        print(f"\n物件ページへ: {href}")

        full_url = href if href.startswith('http') else f"https://www.mansion-review.jp{href}"
        page.goto(full_url)
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_mr_mansion.png", full_page=True)

        # 販売履歴を探す
        print(f"物件URL: {page.url}")

        # ページ内のナビゲーションリンクを確認
        nav_links = page.locator('a, button')
        for i in range(nav_links.count()):
            try:
                text = nav_links.nth(i).text_content().strip()[:50]
                href = nav_links.nth(i).get_attribute('href') or ''
                if '販売' in text or '履歴' in text or '売出' in text or 'history' in href.lower():
                    visible = nav_links.nth(i).is_visible()
                    print(f"  販売関連: [{text}] href={href} visible={visible}")
            except:
                pass

        # 試す: 物件URLに/history/を追加
        mansion_id = re.search(r'/mansion/(\d+)\.html', page.url)
        if mansion_id:
            mid = mansion_id.group(1)
            # 販売履歴URL候補
            candidates = [
                f"https://www.mansion-review.jp/mansion/{mid}/history/",
                f"https://www.mansion-review.jp/mansion/{mid}/price/",
                f"https://www.mansion-review.jp/mansion/{mid}/sale/",
            ]
            for url in candidates:
                resp = page.goto(url)
                if resp and resp.status == 200:
                    print(f"\n販売履歴URL見つかった: {url}")
                    page.wait_for_timeout(2000)
                    page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_mr_history.png", full_page=True)
                    break
                else:
                    print(f"  {url} -> {resp.status if resp else 'no response'}")

        browser.close()

if __name__ == "__main__":
    debug()
