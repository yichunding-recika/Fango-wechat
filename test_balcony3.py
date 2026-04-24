"""
测试脚本3：从前5个物件的詳細页面提取バルコニー方向
"""
import os
import json
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")

def extract_balcony_direction(page):
    """从当前詳細页面提取バルコニー方向"""
    return page.evaluate("""
        () => {
            const body = document.body.innerText;
            const lines = body.split('\\n');
            for (let i = 0; i < lines.length; i++) {
                if (lines[i].trim() === 'バルコニー方向') {
                    // 下一行就是值
                    const val = (lines[i+1] || '').trim();
                    // 如果下一行是另一个标签名（如増改築年月），说明方向为空
                    if (val.includes('増改築') || val.includes('年月')) {
                        return '';
                    }
                    return val;
                }
            }
            return '';
        }
    """)

def test():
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
        print("✓ 登录成功")

        # ===== 进入売買物件検索 =====
        page.locator('text=売買 物件検索').first.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        # ===== 填写条件 =====
        page.locator('label:has-text("在庫")').first.click()
        page.wait_for_timeout(300)
        shubetsu_select = page.locator('span:has-text("物件種別１")').first.locator('..').locator('..').locator('select').first
        shubetsu_select.select_option(value="03")
        page.wait_for_timeout(500)
        page.locator('label:has-text("所有権のみ")').first.click()
        page.wait_for_timeout(300)
        todofuken_input = page.locator('span:has-text("都道府県名")').first.locator('../..').locator('input.p-textbox-input').first
        todofuken_input.click()
        todofuken_input.fill('東京都')
        todofuken_input.dispatch_event('change')
        page.wait_for_timeout(500)
        shozaichi_input = page.locator('span:has-text("所在地名１")').first.locator('../..').locator('input.p-textbox-input').first
        shozaichi_input.click()
        shozaichi_input.fill('新宿区')
        shozaichi_input.dispatch_event('change')
        page.wait_for_timeout(500)
        senyuu_input = page.locator('span:has-text("専有面積")').first.locator('../..').locator('input.p-textbox-input').first
        senyuu_input.click()
        senyuu_input.fill('30')
        senyuu_input.dispatch_event('change')
        page.wait_for_timeout(300)
        touroku_section = page.locator('span:has-text("登録年月日")').first.locator('../../..')
        touroku_section.locator('label:has-text("当日")').click()
        page.wait_for_timeout(300)
        henkou_section = page.locator('span:has-text("変更年月日")').first.locator('../../..')
        henkou_section.locator('label:has-text("当日")').click()
        page.wait_for_timeout(300)

        # ===== 搜索 =====
        search_btn = page.locator('button:has-text("検索")').last
        search_btn.scroll_into_view_if_needed()
        page.wait_for_timeout(500)
        search_btn.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(5000)
        print("✓ 搜索完成")

        # ===== 逐个打开前5个物件的詳細页面 =====
        rows = page.locator('.p-table-body-row')
        total = rows.count()
        test_count = min(5, total)
        print(f"\n共 {total} 条结果，测试前 {test_count} 个物件")

        for i in range(test_count):
            row = rows.nth(i)
            building_name = row.locator('.p-table-body-item').nth(11).inner_text().strip()
            bukken_no = row.locator('.p-table-body-item').nth(3).inner_text().strip()

            # 点击詳細
            detail_btn = row.locator('button:has-text("詳細")')
            detail_btn.click()
            page.wait_for_load_state("networkidle")
            page.wait_for_timeout(2000)

            # 提取バルコニー方向
            direction = extract_balcony_direction(page)
            print(f"  [{i+1}] {bukken_no} | {building_name} → バルコニー方向: 「{direction}」")

            # 返回搜索结果
            page.go_back()
            page.wait_for_load_state("networkidle")
            page.wait_for_timeout(2000)

        browser.close()
        print("\n✓ 测试完成")

if __name__ == "__main__":
    test()
