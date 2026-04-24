import os
import time
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv()

USERNAME = os.getenv("REBC_USERNAME")
PASSWORD = os.getenv("REBC_PASSWORD")

def login_rebc():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()

        page.goto("https://www.rebc.jp/service/login")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)

        # 输入邮箱/ID
        email_input = page.locator('input[type="email"], input[type="text"], input[name*="mail"], input[name*="id"], input[name*="login"]').first
        email_input.wait_for(timeout=15000)
        email_input.click()
        email_input.fill(USERNAME)
        page.wait_for_timeout(500)

        # 输入密码
        password_input = page.locator('input[type="password"]').first
        password_input.click()
        password_input.fill(PASSWORD)
        page.wait_for_timeout(500)

        # 点击登录按钮
        login_btn = page.locator('button[type="submit"], input[type="submit"], button:has-text("ログイン"), button:has-text("login"), button:has-text("Login")').first
        login_btn.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_rebc_login.png", full_page=True)
        print(f"✓ 登录完成！URL: {page.url}")

        # 保持浏览器打开
        while browser.contexts:
            try:
                time.sleep(1)
            except KeyboardInterrupt:
                break

        browser.close()

if __name__ == "__main__":
    login_rebc()
