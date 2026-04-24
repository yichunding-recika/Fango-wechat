"""
测试脚本：登录 REINS → 搜索 → 打开第一个物件的詳細页面 → 查找バルコニー方向
"""
import os
import json
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")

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

        # ===== 查找搜索结果中的操作按钮 =====
        print("\n===== 搜索结果行中的按钮/链接 =====")
        buttons_info = page.evaluate("""
            () => {
                const rows = document.querySelectorAll('.p-table-body-row');
                if (rows.length === 0) return {error: 'no rows found'};

                const firstRow = rows[0];
                // 查找行内所有按钮和链接
                const buttons = firstRow.querySelectorAll('button, a, [role="button"]');
                const result = [];
                for (const btn of buttons) {
                    result.push({
                        tag: btn.tagName,
                        text: btn.innerText.trim().substring(0, 50),
                        class: btn.className.substring(0, 100),
                        href: btn.getAttribute('href') || '',
                        onclick: btn.getAttribute('onclick') || '',
                    });
                }

                // 也查找所有 cell 的内容
                const cells = firstRow.querySelectorAll('.p-table-body-item');
                const cellTexts = [];
                for (let i = 0; i < cells.length; i++) {
                    const cell = cells[i];
                    const hasBtn = cell.querySelector('button, a');
                    cellTexts.push({
                        index: i,
                        text: cell.innerText.trim().substring(0, 50),
                        hasButton: !!hasBtn,
                        buttonText: hasBtn ? hasBtn.innerText.trim().substring(0, 30) : '',
                        html: cell.innerHTML.substring(0, 200),
                    });
                }
                return {buttons: result, cells: cellTexts};
            }
        """)
        print(json.dumps(buttons_info, ensure_ascii=False, indent=2))

        # ===== 尝试点击第一个物件的「詳細」按钮 =====
        print("\n===== 尝试打开詳細页面 =====")
        detail_btn = page.locator('.p-table-body-row').first.locator('button:has-text("詳細"), a:has-text("詳細")')
        if detail_btn.count() > 0:
            print(f"找到詳細按钮: {detail_btn.first.inner_text()}")
            detail_btn.first.click()
            page.wait_for_load_state("networkidle")
            page.wait_for_timeout(3000)
            print(f"当前URL: {page.url}")

            # 在詳細页面查找バルコニー方向
            balcony_info = page.evaluate("""
                () => {
                    const body = document.body.innerText;
                    const idx = body.indexOf('バルコニー');
                    if (idx >= 0) {
                        return {found: true, context: body.substring(Math.max(0, idx-50), idx+100)};
                    }

                    // 也搜索方向相关的内容
                    const direction_idx = body.indexOf('方向');
                    if (direction_idx >= 0) {
                        return {found_direction: true, context: body.substring(Math.max(0, direction_idx-50), direction_idx+100)};
                    }

                    return {found: false, page_text_length: body.length, first_500: body.substring(0, 500)};
                }
            """)
            print("バルコニー方向 查找结果:")
            print(json.dumps(balcony_info, ensure_ascii=False, indent=2))

            # 截图保存
            page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_detail.png", full_page=True)
            print("✓ 詳細页面截图已保存")
        else:
            print("未找到詳細按钮，尝试其他方式...")
            # 尝试点击图面按钮
            zuumen_btn = page.locator('.p-table-body-row').first.locator('button:has-text("図面"), a:has-text("図面")')
            if zuumen_btn.count() > 0:
                print(f"找到図面按钮: {zuumen_btn.first.inner_text()}")
            else:
                print("也未找到図面按钮")

        browser.close()

if __name__ == "__main__":
    test()
