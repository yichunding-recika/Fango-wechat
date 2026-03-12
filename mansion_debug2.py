import time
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
        print(f"登录完成")

        # 回到首页找搜索框
        page.goto("https://www.mansion-review.jp/")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)

        # 查找所有form和搜索input
        forms = page.evaluate("""
            () => {
                const forms = document.querySelectorAll('form');
                return Array.from(forms).map(f => ({
                    action: f.action,
                    method: f.method,
                    inputs: Array.from(f.querySelectorAll('input')).map(i => ({
                        type: i.type, name: i.name, placeholder: i.placeholder, value: i.value
                    }))
                }));
            }
        """)
        for i, f in enumerate(forms):
            if any('search' in str(inp).lower() or 'keyword' in str(inp).lower() or 'word' in str(inp).lower() or 'マンション' in str(inp) for inp in f['inputs']):
                print(f"Form[{i}]: action={f['action']} method={f['method']}")
                for inp in f['inputs']:
                    print(f"  {inp}")

        # 找マンション名で検索的输入框
        search_inputs = page.locator('input[placeholder*="マンション"], input[name*="mansion"], input[name*="word"], input[name*="keyword"], input[name*="search"]')
        print(f"\n検索input数: {search_inputs.count()}")
        for i in range(search_inputs.count()):
            attrs = search_inputs.nth(i).evaluate("el => ({ type: el.type, name: el.name, placeholder: el.placeholder, form: el.form ? el.form.action : 'none' })")
            print(f"  [{i}]: {attrs}")

        # 试试Google式搜索: site:mansion-review.jp パインクレスト信濃町
        # 或者用マンション名搜索
        # 找到搜索框并输入
        visible_search = None
        for i in range(search_inputs.count()):
            if search_inputs.nth(i).is_visible():
                visible_search = search_inputs.nth(i)
                print(f"\n可见の検索input: [{i}]")
                break

        if visible_search:
            visible_search.fill("パインクレスト信濃町")
            visible_search.press("Enter")
            page.wait_for_load_state("networkidle")
            page.wait_for_timeout(3000)
            print(f"検索結果URL: {page.url}")
            page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_mr_search2.png", full_page=True)

            # 找结果中的链接
            result_links = page.locator('a[href*="/mansion/"]')
            print(f"結果リンク数: {result_links.count()}")
            for i in range(min(result_links.count(), 15)):
                try:
                    href = result_links.nth(i).get_attribute('href')
                    text = result_links.nth(i).text_content().strip()[:80]
                    if text and '/mansion/' in href and href != 'https://www.mansion-review.jp/mansion/':
                        print(f"  {text} -> {href}")
                except:
                    pass

        browser.close()

if __name__ == "__main__":
    debug()
