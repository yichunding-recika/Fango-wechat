"""
REBC 物件レポート
=================
1. 登录 https://www.rebc.jp/service/login
2. 点击「物件レポート」
3. 保持浏览器打开

运行方法：
  python rebc_report.py
"""

import os
import time
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv()

USERNAME = os.getenv("REBC_USERNAME")
PASSWORD = os.getenv("REBC_PASSWORD")


def login_and_open_report():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()

        # 监听所有新页面
        pages = []
        context.on("page", lambda pg: pages.append(pg))

        page = context.new_page()

        # ===== 登录 =====
        page.goto("https://www.rebc.jp/service/login")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)

        email_input = page.locator('input[type="email"], input[type="text"], input[name*="mail"], input[name*="id"], input[name*="login"]').first
        email_input.wait_for(timeout=15000)
        email_input.click()
        email_input.fill(USERNAME)
        page.wait_for_timeout(500)

        password_input = page.locator('input[type="password"]').first
        password_input.click()
        password_input.fill(PASSWORD)
        page.wait_for_timeout(500)

        login_btn = page.locator('button[type="submit"], input[type="submit"], button:has-text("ログイン"), button:has-text("login"), button:has-text("Login")').first
        login_btn.click()

        # 等待登录完成（可能跳转）
        page.wait_for_timeout(5000)

        # 检查是否有新页面打开
        if pages:
            page = pages[-1]
            page.wait_for_load_state("networkidle")
            page.wait_for_timeout(2000)

        print(f"✓ REBC 登录完成！URL: {page.url}")

        # 截图看当前页面状态
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_rebc_after_login.png", full_page=True)

        # ===== 打开物件レポート =====
        page.goto("https://www.rebc.jp/service/report/conditions?reportType=1")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_rebc_report.png", full_page=True)
        print(f"✓ 物件レポート页面打开！URL: {page.url}")

        # 保持浏览器打开
        while browser.contexts:
            try:
                time.sleep(1)
            except KeyboardInterrupt:
                break

        browser.close()


if __name__ == "__main__":
    login_and_open_report()
