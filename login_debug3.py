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

        # 滚动到所在地部分并截图
        page.locator('text=所在地・沿線').first.scroll_into_view_if_needed()
        page.wait_for_timeout(1000)

        # 截图下半部分
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_lower.png", full_page=True)

        # 所在地セクション周辺のHTMLを取得
        location_html = page.evaluate("""
            () => {
                const h2 = Array.from(document.querySelectorAll('h2')).find(el => el.textContent.includes('所在地'));
                if (h2) {
                    let parent = h2.closest('.container') || h2.closest('.row') || h2.parentElement.parentElement.parentElement;
                    return parent ? parent.innerHTML.substring(0, 3000) : 'parent not found';
                }
                return 'h2 not found';
            }
        """)
        with open("/Users/yichunding/Desktop/Fango-wechat/location_detail.txt", "w") as f:
            f.write(location_html)

        # 也看看所有 a 和 button 元素
        links = page.locator('a')
        count = links.count()
        print(f"共 {count} 个链接")
        for i in range(count):
            try:
                text = links.nth(i).text_content().strip()
                href = links.nth(i).get_attribute('href') or ''
                if '所在地' in text or '都道府県' in text or '東京' in text or '地域' in text or '選択' in text:
                    print(f"  a[{i}]: text={text} href={href}")
            except:
                pass

        browser.close()

if __name__ == "__main__":
    debug()
