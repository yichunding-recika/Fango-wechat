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
        page.set_viewport_size({"width": 1280, "height": 2000})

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

        # 完整页面截图（大视口）
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_fullpage.png", full_page=True)

        # 获取所在地附近的完整HTML - 使用更大的范围
        html = page.evaluate("""
            () => {
                // 找所有包含'所在地'文字的元素
                const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
                const results = [];
                while (walker.nextNode()) {
                    if (walker.currentNode.textContent.includes('所在地')) {
                        let el = walker.currentNode.parentElement;
                        // 向上找到合适的容器
                        for (let i = 0; i < 10; i++) {
                            if (el.parentElement) el = el.parentElement;
                            if (el.innerHTML.length > 1000) break;
                        }
                        results.push({
                            tag: el.tagName,
                            class: el.className,
                            htmlLen: el.innerHTML.length,
                            html: el.innerHTML.substring(0, 3000)
                        });
                    }
                }
                return JSON.stringify(results, null, 2);
            }
        """)
        with open("/Users/yichunding/Desktop/Fango-wechat/location_full.txt", "w") as f:
            f.write(html)

        # 检查是否有iframe
        frames = page.frames
        print(f"页面有 {len(frames)} 个 frame")
        for f in frames:
            print(f"  frame: {f.url}")

        # 检查是否有tab标签
        tabs = page.locator('[role="tab"], .nav-tab, .tab, [class*="tab"]')
        print(f"\nTab元素数量: {tabs.count()}")
        for i in range(min(tabs.count(), 10)):
            try:
                text = tabs.nth(i).text_content().strip()
                print(f"  tab[{i}]: {text}")
            except:
                pass

        browser.close()

if __name__ == "__main__":
    debug()
