"""
测试脚本2：登录 REINS → 搜索 → 在詳細页面搜索バルコニー方向的完整位置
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

        # ===== 打开第一个物件的詳細 =====
        detail_btn = page.locator('.p-table-body-row').first.locator('button:has-text("詳細")')
        detail_btn.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        print("✓ 打开詳細页面")

        # 搜索所有包含「バルコニー」或「方向」的文本
        result = page.evaluate("""
            () => {
                const body = document.body.innerText;
                const lines = body.split('\\n');
                const matches = [];
                for (let i = 0; i < lines.length; i++) {
                    const line = lines[i].trim();
                    if (line.includes('バルコニー') || line.includes('方向') || line.includes('向き')) {
                        // 包含前后几行上下文
                        const context = [];
                        for (let j = Math.max(0, i-2); j <= Math.min(lines.length-1, i+2); j++) {
                            context.push(`L${j}: ${lines[j].trim()}`);
                        }
                        matches.push({line_num: i, text: line, context: context});
                    }
                }
                return matches;
            }
        """)
        print("\n===== バルコニー / 方向 / 向き 关键词搜索结果 =====")
        print(json.dumps(result, ensure_ascii=False, indent=2))

        # 也看看詳細页面的完整文本（截取关键部分）
        full_text = page.evaluate("""
            () => {
                return document.body.innerText;
            }
        """)
        print(f"\n===== 詳細页面全文（{len(full_text)} 字符）=====")
        print(full_text[:3000])
        print("\n... (截断) ...")

        # ===== 回到搜索结果，试试図面页面 =====
        print("\n===== 尝试図面页面 =====")
        page.go_back()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        zuumen_btn = page.locator('.p-table-body-row').first.locator('button:has-text("図面")')
        if zuumen_btn.count() > 0:
            zuumen_btn.click()
            page.wait_for_load_state("networkidle")
            page.wait_for_timeout(3000)
            print(f"✓ 打开図面页面, URL: {page.url}")

            zuumen_result = page.evaluate("""
                () => {
                    const body = document.body.innerText;
                    const lines = body.split('\\n');
                    const matches = [];
                    for (let i = 0; i < lines.length; i++) {
                        const line = lines[i].trim();
                        if (line.includes('バルコニー') || line.includes('方向') || line.includes('向き')) {
                            const context = [];
                            for (let j = Math.max(0, i-2); j <= Math.min(lines.length-1, i+2); j++) {
                                context.push(`L${j}: ${lines[j].trim()}`);
                            }
                            matches.push({line_num: i, text: line, context: context});
                        }
                    }
                    return matches;
                }
            """)
            print("図面页面 バルコニー/方向 搜索结果:")
            print(json.dumps(zuumen_result, ensure_ascii=False, indent=2))
            page.screenshot(path="/Users/yichunding/Desktop/Fango-wechat/screenshot_zuumen.png", full_page=True)
        else:
            print("未找到図面按钮")

        browser.close()

if __name__ == "__main__":
    test()
