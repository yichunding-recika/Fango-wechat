"""
REBC 物件レポート自動作成
========================
1. 登录 REBC
2. 从 REINS Excel 读取建物名和所在地
3. 逐个搜索（先マンション名検索、未命中则住所検索）
4. 調査対象範囲 500m
5. レポート作成

运行方法：
  python rebc_report_auto.py
"""

import os
import time
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook

load_dotenv()

USERNAME = os.getenv("REBC_USERNAME")
PASSWORD = os.getenv("REBC_PASSWORD")

REINS_PATH = "/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260318.xlsx"
REPORT_URL = "https://www.rebc.jp/service/report/conditions?reportType=1"


def read_reins_data():
    """REINS Excel から建物名・所在地を読み取る（重複除外）"""
    wb = load_workbook(REINS_PATH)
    ws = wb['REINS物件一覧']
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    bldg_col = headers.index('建物名') + 1
    addr_col = headers.index('所在地') + 1

    seen = set()
    properties = []
    for row in range(2, ws.max_row + 1):
        bldg = (ws.cell(row, bldg_col).value or '').strip()
        addr = (ws.cell(row, addr_col).value or '').strip()
        if bldg and bldg not in seen:
            seen.add(bldg)
            properties.append({"building": bldg, "address": addr})

    return properties


def try_mansion_search(page, building):
    """マンション名で検索"""
    # マンション名で検索ラジオを選択
    page.locator('#srchtype_name').click()
    page.wait_for_timeout(1000)

    # 検索入力
    search_input = page.locator('#address')
    search_input.click()
    search_input.fill('')
    search_input.fill(building)
    page.wait_for_timeout(500)

    # 検索ボタン
    page.locator('#mansion_search_btn1').click()
    page.wait_for_timeout(3000)

    # 検索結果の候補リストを確認
    # 候補が表示されたらクリック
    suggestions = page.locator('#address_list li, .ui-autocomplete li, .suggest-list li, #searchResult li, #mansion_list li')
    if suggestions.count() > 0:
        suggestions.first.click()
        page.wait_for_timeout(2000)
        print(f"    ✓ マンション名で命中（候補リストから選択）")
        return True

    # 地図にピンが立ったか確認（lat/lngが設定されたか）
    lat = page.locator('#lat').input_value()
    if lat and lat.strip():
        print(f"    ✓ マンション名で命中")
        return True

    return False


def try_address_search(page, address):
    """住所で検索"""
    # 住所で検索ラジオを選択
    page.locator('#srchtype_address').click()
    page.wait_for_timeout(1000)

    # 住所入力
    search_input = page.locator('#address_basic')
    search_input.click()
    search_input.fill('')
    search_input.fill(address)
    page.wait_for_timeout(500)

    # 検索ボタン
    page.locator('#address_search_btn').click()
    page.wait_for_timeout(3000)

    # 候補リスト確認
    suggestions = page.locator('#address_list li, .ui-autocomplete li, .suggest-list li, #searchResult li')
    if suggestions.count() > 0:
        suggestions.first.click()
        page.wait_for_timeout(2000)
        print(f"    ✓ 住所で命中（候補リストから選択）")
        return True

    # lat確認
    lat = page.locator('#lat').input_value()
    if lat and lat.strip():
        print(f"    ✓ 住所で命中")
        return True

    return False


def set_radius_500(page):
    """調査対象範囲を 500m に設定"""
    # JS で直接値を設定（要素が非表示の場合があるため）
    page.evaluate("""
        () => {
            const radiusOrg = document.getElementById('radiusOrg');
            if (radiusOrg) {
                radiusOrg.value = '500';
                radiusOrg.dispatchEvent(new Event('change', {bubbles: true}));
            }
            // hidden の radius も設定
            const radiusFields = document.querySelectorAll('input[name="radius"]');
            radiusFields.forEach(el => {
                el.value = '500';
                el.dispatchEvent(new Event('change', {bubbles: true}));
            });
        }
    """)
    page.wait_for_timeout(500)
    print(f"    ✓ 調査対象範囲: 500m")


def create_report(page):
    """レポート作成を実行"""
    # 「レポート作成」ボタン（モーダルを開く）
    report_btn = page.locator('a#modal-open')
    if report_btn.count() > 0:
        try:
            report_btn.click(timeout=5000)
        except:
            page.evaluate('() => document.getElementById("modal-open").click()')
        page.wait_for_timeout(3000)

        # モーダル内の「レポート出力」ボタン
        output_btn = page.locator('#btn_report')
        if output_btn.count() > 0:
            try:
                output_btn.click(timeout=5000)
            except:
                page.evaluate('() => document.getElementById("btn_report").click()')
            page.wait_for_timeout(10000)
            print(f"    ✓ レポート出力実行")
            return True

    print(f"    ✗ レポート作成ボタンが見つかりません")
    return False


def process_property(page, building, address, idx, total):
    """1物件の処理"""
    # レポートページに移動
    page.goto(REPORT_URL)
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)

    print(f"\n  [{idx}/{total}] {building}")

    # マンション名で検索
    found = try_mansion_search(page, building)

    # 未命中なら住所で検索
    if not found and address:
        print(f"    マンション名で未命中 → 住所で検索: {address}")
        # ページをリロードしてやり直す
        page.goto(REPORT_URL)
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)
        found = try_address_search(page, address)

    if not found:
        print(f"    ✗ 検索失敗（マンション名・住所とも未命中）")
        return False

    # 調査対象範囲 500m
    set_radius_500(page)

    # レポート作成
    create_report(page)

    return True


def main():
    properties = read_reins_data()
    print(f"REINS データ: {len(properties)} 件（重複除外）")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()

        # ===== REBC 登录 =====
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

        login_btn = page.locator('button[type="submit"], input[type="submit"], button:has-text("ログイン")').first
        login_btn.click()
        page.wait_for_timeout(5000)
        print(f"✓ REBC 登录完成！URL: {page.url}")

        # ===== 逐个物件処理 =====
        success = 0
        fail = 0
        for idx, prop in enumerate(properties, 1):
            result = process_property(
                page,
                prop["building"], prop["address"],
                idx, len(properties)
            )
            if result:
                success += 1
            else:
                fail += 1

        print(f"\n{'=' * 50}")
        print(f"✓ 完了！成功: {success} 件, 失敗: {fail} 件")
        print(f"{'=' * 50}")

        # 保持浏览器打开
        while browser.contexts:
            try:
                time.sleep(1)
            except KeyboardInterrupt:
                break

        browser.close()


if __name__ == "__main__":
    main()
