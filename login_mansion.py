import time
from playwright.sync_api import sync_playwright

EMAIL = "yichun_ding@recika.jp"
PASSWORD = "Ango1234"

def login():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.set_viewport_size({"width": 1280, "height": 900})

        page.goto("https://www.mansion-review.jp/")
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)

        # JS直接填入登录表单并提交
        page.evaluate("""
            (c) => {
                const form = document.querySelector('#loginArea form');
                if (form) {
                    form.querySelector('input[name="mail"]').value = c.email;
                    form.querySelector('input[name="login_password"]').value = c.password;
                    form.submit();
                }
            }
        """, {"email": EMAIL, "password": PASSWORD})

        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)
        print(f"登录成功！URL: {page.url}")

        # 保持浏览器打开
        while browser.contexts:
            try:
                time.sleep(1)
            except KeyboardInterrupt:
                break

        browser.close()

if __name__ == "__main__":
    login()
