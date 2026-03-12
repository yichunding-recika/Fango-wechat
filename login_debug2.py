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

        # 打印页面HTML结构（物件種別附近）
        html = page.locator('.container, .main-content, form, [class*="search"]').first.inner_html()

        # 保存HTML以供分析
        with open("/Users/yichunding/Desktop/Fango-wechat/page_html.txt", "w") as f:
            f.write(html)

        # 查找所有可见的下拉组件
        print("=== 所有 label 元素 ===")
        labels = page.locator('label')
        for i in range(min(labels.count(), 30)):
            try:
                text = labels.nth(i).text_content().strip()
                if text:
                    print(f"  label[{i}]: {text}")
            except:
                pass

        print("\n=== 物件種別附近的元素 ===")
        # 找物件種別1的下拉
        shubetsu_area = page.locator('text=物件種別１').first
        parent = shubetsu_area.locator('..')
        parent_html = parent.inner_html()
        print(parent_html[:500])

        print("\n=== 所有 radio/checkbox ===")
        radios = page.locator('input[type="radio"]')
        for i in range(min(radios.count(), 20)):
            try:
                attrs = radios.nth(i).evaluate("el => ({ id: el.id, name: el.name, value: el.value, checked: el.checked })")
                # 找对应的 label
                label_text = ""
                try:
                    label_text = page.locator(f'label[for="{attrs["id"]}"]').text_content().strip()
                except:
                    pass
                print(f"  radio[{i}]: {attrs} label: {label_text}")
            except:
                pass

        # 截图
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_debug.png", full_page=True)
        print("\n调试完成！")
        browser.close()

if __name__ == "__main__":
    debug()
