import os
import time
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")

def login_and_search():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()

        # ===== 登录 =====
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
        print("登录成功！")

        # ===== 进入売買物件検索 =====
        page.locator('text=売買 物件検索').first.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        print("进入売買検索页面")

        # ===== 填写搜索条件 =====

        # 1. 対象区分: 在庫（用label文本点击）
        page.locator('label:has-text("在庫")').first.click()
        page.wait_for_timeout(300)
        print("✓ 対象区分: 在庫")

        # 2. 物件種別１: 売マンション
        # 找到「物件種別１」标签旁边的select
        shubetsu_select = page.locator('span:has-text("物件種別１")').first.locator('..').locator('..').locator('select').first
        shubetsu_select.select_option(value="03")
        page.wait_for_timeout(500)
        print("✓ 物件種別１: 売マンション")

        # 3. 土地権利/借地権種類: 所有権のみ
        page.locator('label:has-text("所有権のみ")').first.click()
        page.wait_for_timeout(300)
        print("✓ 土地権利: 所有権のみ")

        # 4. 所在地: 東京都 新宿区
        # 都道府県名の入力欄を探す: 「都道府県名」ラベルの近くのinput
        todofuken_input = page.locator('span:has-text("都道府県名")').first.locator('../..').locator('input.p-textbox-input').first
        todofuken_input.click()
        todofuken_input.fill('東京都')
        todofuken_input.dispatch_event('change')
        page.wait_for_timeout(500)

        # 所在地名１
        shozaichi_input = page.locator('span:has-text("所在地名１")').first.locator('../..').locator('input.p-textbox-input').first
        shozaichi_input.click()
        shozaichi_input.fill('新宿区')
        shozaichi_input.dispatch_event('change')
        page.wait_for_timeout(500)
        print("✓ 所在地: 東京都 新宿区")

        # 5. 専有面積: 30㎡以上
        senyuu_input = page.locator('span:has-text("専有面積")').first.locator('../..').locator('input.p-textbox-input').first
        senyuu_input.click()
        senyuu_input.fill('30')
        senyuu_input.dispatch_event('change')
        page.wait_for_timeout(300)
        print("✓ 専有面積: 30㎡以上")

        # 6. 登録年月日: 当日
        # 「登録年月日」セクション内の「当日」ラベルをクリック
        touroku_section = page.locator('span:has-text("登録年月日")').first.locator('../../..')
        touroku_section.locator('label:has-text("当日")').click()
        page.wait_for_timeout(300)
        print("✓ 登録年月日: 当日")

        # 6. 変更年月日: 当日
        henkou_section = page.locator('span:has-text("変更年月日")').first.locator('../../..')
        henkou_section.locator('label:has-text("当日")').click()
        page.wait_for_timeout(300)
        print("✓ 変更年月日: 当日")

        # 截图确认条件
        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_conditions.png", full_page=True)
        print("所有条件已填写！")

        # 7. 点击検索
        search_btn = page.locator('button:has-text("検索")').last
        search_btn.scroll_into_view_if_needed()
        page.wait_for_timeout(500)
        search_btn.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(5000)

        page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_results.png", full_page=True)
        print(f"搜索完成！URL: {page.url}")

        # 保持浏览器打开
        while browser.contexts:
            try:
                time.sleep(1)
            except KeyboardInterrupt:
                break

        browser.close()

if __name__ == "__main__":
    login_and_search()
