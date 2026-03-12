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

        # 获取所在地部分的HTML
        location_html = page.evaluate("""
            () => {
                const els = document.querySelectorAll('h2');
                for (const el of els) {
                    if (el.textContent.includes('所在地')) {
                        // 获取h2后面的兄弟元素
                        let result = el.outerHTML;
                        let sibling = el.nextElementSibling;
                        while (sibling) {
                            result += sibling.outerHTML;
                            if (result.length > 5000) break;
                            sibling = sibling.nextElementSibling;
                        }
                        // 也获取父元素
                        let parent = el.parentElement;
                        return parent.innerHTML.substring(0, 5000);
                    }
                }
                return 'not found';
            }
        """)
        with open("/Users/yichunding/Desktop/Fango-wechat/location_detail2.txt", "w") as f:
            f.write(location_html)
        print(f"Location HTML saved, length: {len(location_html)}")

        # 查找所有button的文字
        print("\n=== 所有button ===")
        buttons = page.locator('button')
        for i in range(buttons.count()):
            try:
                text = buttons.nth(i).text_content().strip()
                visible = buttons.nth(i).is_visible()
                if visible:
                    print(f"  btn[{i}]: {text}")
            except:
                pass

        # 滚动到页面底部截图
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(1000)
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_bottom.png")

        browser.close()

if __name__ == "__main__":
    debug()
