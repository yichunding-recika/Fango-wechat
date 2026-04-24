import os
import time
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv()

USERNAME = os.getenv("REINS_USERNAME")
PASSWORD = os.getenv("REINS_PASSWORD")

def check():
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
        print("✓ 登录成功")

        # 进入検索
        page.locator('text=売買 物件検索').first.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        # 填写条件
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

        # 搜索
        search_btn = page.locator('button:has-text("検索")').last
        search_btn.scroll_into_view_if_needed()
        page.wait_for_timeout(500)
        search_btn.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(5000)
        print("✓ 搜索完成")

        # 检查翻页区域的HTML结构
        paginator_html = page.evaluate("""
            () => {
                // 尝试多种可能的翻页组件选择器
                const selectors = [
                    '.p-paginator', '.paginator', '.pagination',
                    '[class*="paginator"]', '[class*="pagination"]',
                    '[class*="paging"]', '[class*="page-nav"]'
                ];
                for (const sel of selectors) {
                    const el = document.querySelector(sel);
                    if (el) return { selector: sel, html: el.outerHTML.substring(0, 2000) };
                }

                // 查找包含页码文字的元素
                const allElements = document.querySelectorAll('*');
                for (const el of allElements) {
                    const text = el.innerText || '';
                    if (text.match(/\\d+\\s*\\/\\s*\\d+/) || text.match(/\\d+件/) || text.includes('次へ')) {
                        if (el.children.length < 10) {
                            return { selector: 'text-match', html: el.outerHTML.substring(0, 2000) };
                        }
                    }
                }

                // 查找所有button
                const buttons = document.querySelectorAll('button');
                const btnInfo = [];
                for (const btn of buttons) {
                    const text = btn.innerText.trim();
                    const cls = btn.className;
                    if (text.includes('>') || text.includes('次') || text.includes('page') || cls.includes('page') || cls.includes('next')) {
                        btnInfo.push({ text, class: cls, tag: btn.tagName, html: btn.outerHTML.substring(0, 500) });
                    }
                }
                return { buttons: btnInfo };
            }
        """)
        print("翻页结构:")
        import json
        print(json.dumps(paginator_html, ensure_ascii=False, indent=2))

        browser.close()

if __name__ == "__main__":
    check()
