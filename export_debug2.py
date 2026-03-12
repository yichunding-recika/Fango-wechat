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
        search_btn = page.locator('button:has-text("検索")').last
        search_btn.scroll_into_view_if_needed()
        page.wait_for_timeout(500)
        search_btn.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(5000)

        # 保存整个页面的HTML
        full_html = page.content()
        with open("/Users/yichunding/Desktop/Fango-wechat/result_full.html", "w") as f:
            f.write(full_html)
        print(f"HTML保存完毕, 长度: {len(full_html)}")

        # 查找物件番号等关键元素
        result = page.evaluate("""
            () => {
                const body = document.body.innerHTML;
                // 查找包含物件番号的元素
                const allElements = document.querySelectorAll('*');
                const patterns = {};
                for (const el of allElements) {
                    if (el.children.length === 0 && el.textContent.trim()) {
                        const text = el.textContent.trim();
                        if (text.includes('物件番号') || text.match(/^\\d{13}$/)) {
                            patterns[el.tagName + '.' + el.className] = (patterns[el.tagName + '.' + el.className] || 0) + 1;
                        }
                    }
                }

                // 找列表项的class pattern
                const items = document.querySelectorAll('[class*="list"], [class*="item"], [class*="row"], [class*="card"]');
                const itemPatterns = {};
                for (const item of items) {
                    const key = item.tagName + '.' + item.className.substring(0, 50);
                    itemPatterns[key] = (itemPatterns[key] || 0) + 1;
                }

                // 过滤出现多次的pattern（可能是列表项）
                const repeated = {};
                for (const [k, v] of Object.entries(itemPatterns)) {
                    if (v >= 5 && v <= 60) repeated[k] = v;
                }

                return { patterns, repeated };
            }
        """)
        print("物件番号パターン:", result['patterns'])
        print("繰り返しパターン:", result['repeated'])

        # 尝试获取分页信息
        page_info = page.locator('text=/\\d+～\\d+件/').first
        try:
            print(f"分页信息: {page_info.text_content()}")
        except:
            print("分页信息未找到")

        # 看看有没有「全選択」按钮旁边的内容
        page_text = page.locator('text=ページ内全選択').first
        try:
            parent = page_text.locator('../../..')
            print(f"選択周辺: {parent.text_content()[:200]}")
        except:
            pass

        browser.close()

if __name__ == "__main__":
    debug()
