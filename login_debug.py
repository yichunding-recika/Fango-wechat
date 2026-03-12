import os
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")

def login():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()

        # 打开登录页面
        page.goto("https://system.reins.jp/login/main/KG/GKG001200")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        # 截图1: 登录页面加载后
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_1_loaded.png", full_page=True)
        print("截图1已保存: 页面加载后")

        # 打印页面上所有 input 元素信息
        inputs = page.locator('input')
        count = inputs.count()
        print(f"页面上共有 {count} 个 input 元素:")
        for i in range(count):
            el = inputs.nth(i)
            attrs = el.evaluate("el => ({ type: el.type, name: el.name, id: el.id, placeholder: el.placeholder, value: el.value })")
            print(f"  [{i}] {attrs}")

        # 打印所有按钮
        buttons = page.locator('button')
        btn_count = buttons.count()
        print(f"页面上共有 {btn_count} 个 button 元素:")
        for i in range(btn_count):
            el = buttons.nth(i)
            attrs = el.evaluate("el => ({ type: el.type, text: el.textContent.trim(), disabled: el.disabled, class: el.className })")
            print(f"  [{i}] {attrs}")

        # 填入账号密码
        username_input = page.locator('input[type="text"]').first
        username_input.click()
        username_input.type(USERNAME, delay=50)

        password_input = page.locator('input[type="password"]').first
        password_input.click()
        password_input.type(PASSWORD, delay=50)

        # 触发 blur
        page.locator('body').click(position={"x": 0, "y": 0})
        page.wait_for_timeout(2000)

        # 截图2: 填入后
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_2_filled.png", full_page=True)
        print("截图2已保存: 填入账号密码后")

        # 再次检查按钮状态
        login_btn = page.locator('button:has-text("ログイン")').first
        btn_state = login_btn.evaluate("el => ({ disabled: el.disabled, text: el.textContent.trim(), class: el.className })")
        print(f"登录按钮状态: {btn_state}")

        # 强制点击登录
        login_btn.click(force=True)
        page.wait_for_timeout(5000)

        # 截图3: 点击后
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_3_after_click.png", full_page=True)
        print(f"截图3已保存: 点击登录后")
        print(f"当前URL: {page.url}")

        browser.close()

if __name__ == "__main__":
    login()
