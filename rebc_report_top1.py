"""
REBC 物件レポート — 乖離率 < 0 の全物件
==========================================
1. REINS Excel から乖離率 < 0 の物件を抽出
2. 登录 REBC（1回のみ）
3. 各物件について：検索 → 条件入力 → コンテンツ選択 → レポート出力 → データ抽出
4. 結果を一覧表示
"""

import os
import re
import sys
import time
import functools
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook

load_dotenv()

USERNAME = os.getenv("REBC_USERNAME")
PASSWORD = os.getenv("REBC_PASSWORD")

REINS_PATH = "/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260318.xlsx"
REPORT_URL = "https://www.rebc.jp/service/report/conditions?reportType=1"

DIRECTION_MAP = {
    "北": "1", "北東": "2", "東": "3", "南東": "4",
    "南": "5", "南西": "6", "西": "7", "北西": "8",
}


def read_negative_deviation_properties():
    """乖離率 < 0 の物件を全て読み取る"""
    wb = load_workbook(REINS_PATH)
    ws = wb['REINS物件一覧']
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]

    properties = []
    for row in range(2, ws.max_row + 1):
        data = {}
        for col in range(1, ws.max_column + 1):
            data[headers[col - 1]] = ws.cell(row, col).value

        dev_str = str(data.get('MR乖離率') or '')
        if '-' in dev_str:
            try:
                dev_val = float(dev_str.replace('%', ''))
                if dev_val < 0:
                    properties.append(data)
            except ValueError:
                pass

    return properties


def extract_number(text):
    if text is None:
        return ''
    m = re.search(r'[\d.]+', str(text))
    return m.group() if m else str(text)


def process_property(page, context, prop, idx, total):
    """1物件のレポート作成・データ抽出"""
    building = (prop.get('建物名') or '').strip()
    address = (prop.get('所在地') or '').strip()
    area = extract_number(prop.get('専有面積'))
    chiku_year = str(prop.get('築年数') or '')
    direction = (prop.get('バルコニー方向') or '').strip()
    floor = extract_number(prop.get('所在階'))
    total_floors = extract_number(prop.get('地上階層'))
    deviation = prop.get('MR乖離率', '')

    print(f"\n{'=' * 60}")
    print(f"  [{idx}/{total}] {building}（MR乖離率: {deviation}）")
    print(f"  所在地: {address} | 面積: {area}㎡ | 築年数: {chiku_year}年 | 方位: {direction} | {floor}階/{total_floors}階")
    print(f"{'=' * 60}")

    result = {
        'No': prop.get('No.'),
        '建物名': building,
        '所在地': address,
        'MR乖離率': deviation,
        '売買想定単価': '-',
        '利回り相場': '-',
        '売買想定価格': '-',
        'ステータス': '',
    }

    # ===== 物件レポートページに移動 =====
    page.goto(REPORT_URL)
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)

    # ===== 住所で検索（安定性のため住所検索を優先）=====
    print(f"  検索中: {building}")
    found = False

    if address:
        page.locator('#srchtype_address').click()
        page.wait_for_timeout(1000)
        addr_input = page.locator('#address_basic')
        addr_input.click()
        addr_input.fill(address)
        page.wait_for_timeout(500)
        page.locator('#address_search_btn').click()
        page.wait_for_timeout(5000)

        lat = page.locator('#lat').input_value()
        if lat and lat.strip():
            found = True
            print(f"    ✓ 住所で命中: {address}")

    # 住所で未命中ならマンション名で検索
    if not found:
        print(f"    住所で未命中 → マンション名で検索: {building}")
        page.goto(REPORT_URL)
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)

        page.locator('#srchtype_name').click()
        page.wait_for_timeout(1000)
        search_input = page.locator('#address')
        search_input.click()
        search_input.fill(building)
        page.wait_for_timeout(500)
        page.locator('#mansion_search_btn1').click()
        page.wait_for_timeout(5000)

        lat = page.locator('#lat').input_value()
        if lat and lat.strip():
            found = True
            print(f"    ✓ マンション名で命中")

    if not found:
        print(f"    ✗ 検索失敗")
        result['ステータス'] = '検索失敗'
        return result

    # ===== 調査対象範囲 500m =====
    page.evaluate("""
        () => {
            const radiusOrg = document.getElementById('radiusOrg');
            if (radiusOrg) {
                radiusOrg.value = '500';
                radiusOrg.dispatchEvent(new Event('change', {bubbles: true}));
                radiusOrg.dispatchEvent(new Event('input', {bubbles: true}));
            }
            document.querySelectorAll('input[name="radius"]').forEach(el => {
                el.value = '500';
                el.dispatchEvent(new Event('change', {bubbles: true}));
            });
        }
    """)
    page.wait_for_timeout(500)
    page.evaluate('() => { $("#radius").trigger("change"); }')
    page.wait_for_timeout(5000)
    print(f"    ✓ 調査対象範囲: 500m")

    # ===== モーダル表示 =====
    for wait_i in range(6):
        is_visible = page.evaluate('() => { const el = document.getElementById("modal-open"); return el && el.offsetParent !== null; }')
        if is_visible:
            break
        page.wait_for_timeout(5000)

    page.evaluate('() => document.getElementById("modal-open").click()')
    page.wait_for_timeout(3000)
    print(f"    ✓ モーダル表示")

    # ===== 条件入力 =====
    def fill_field(elem_id, name, value):
        page.evaluate(f"""
            () => {{
                const byId = document.getElementById('{elem_id}');
                if (byId) {{
                    byId.value = '{value}';
                    byId.dispatchEvent(new Event('change', {{bubbles: true}}));
                    byId.dispatchEvent(new Event('input', {{bubbles: true}}));
                }}
                document.querySelectorAll('[name="{name}"]').forEach(el => {{
                    el.value = '{value}';
                    el.dispatchEvent(new Event('change', {{bubbles: true}}));
                    el.dispatchEvent(new Event('input', {{bubbles: true}}));
                }});
            }}
        """)

    fill_field('area', 'temp_SenyuuArea', area)
    fill_field('temp_ChikuYear', 'temp_ChikuYear', chiku_year)
    dir_value = DIRECTION_MAP.get(direction, '-1')
    fill_field('temp_DirectionType', 'temp_DirectionType', dir_value)
    fill_field('temp_Shozaikai', 'temp_Shozaikai', floor)
    fill_field('temp_AboveGrd', 'temp_AboveGrd', total_floors)
    page.wait_for_timeout(500)
    print(f"    ✓ 条件入力完了")

    # ===== コンテンツ選択 =====
    check_all = page.locator('#check_all')
    if check_all.is_checked():
        check_all.click()
        page.wait_for_timeout(500)
    else:
        check_all.click()
        page.wait_for_timeout(300)
        check_all.click()
        page.wait_for_timeout(500)

    page.locator('#checkarea_info_box').click()
    page.wait_for_timeout(300)
    page.locator('#purchaseConfirm_form_temp_baibai_souba').click()
    page.wait_for_timeout(300)
    page.locator('#purchaseConfirm_form_temp_rimawari_souba_manshon').click()
    page.wait_for_timeout(300)
    print(f"    ✓ コンテンツ選択: 調査結果情報 + 売買相場 + 利回り相場")

    # ===== レポート出力 =====
    popup_pages = []

    def on_popup(popup):
        popup_pages.append(popup)

    page.on("popup", on_popup)

    btn = page.locator('#btn_report')
    if btn.count() > 0 and btn.is_visible():
        btn.click(timeout=10000)
        print(f"    ✓ btn_report クリック")
    else:
        page.evaluate('() => { if(typeof submitConditionForm === "function") submitConditionForm(); }')
        print(f"    ✓ submitConditionForm() 呼び出し")
    page.wait_for_timeout(3000)

    # デバッグ: 確認ダイアログの状態をスクリーンショット
    page.screenshot(path=f"/Users/yichunding/Desktop/Fango-wechat/screenshot_confirm_{idx}.png", full_page=True)

    # 確認ダイアログが出るまで待つ（最大10秒）
    confirm_clicked = False
    for wait in range(5):
        page.wait_for_timeout(2000)
        # jQuery UI ダイアログ内の「出力」ボタンを探す
        found_btn = page.evaluate("""
            () => {
                // ui-dialog-buttonset 内のボタン
                const dialogBtns = document.querySelectorAll('.ui-dialog-buttonset button');
                for (const btn of dialogBtns) {
                    if (btn.textContent.includes('出力') && btn.offsetParent !== null) {
                        return { found: true, text: btn.textContent.trim(), method: 'dialog-buttonset' };
                    }
                }
                // ui-button クラス
                const uiBtns = document.querySelectorAll('button.ui-button');
                for (const btn of uiBtns) {
                    if (btn.textContent.includes('出力') && btn.offsetParent !== null) {
                        return { found: true, text: btn.textContent.trim(), method: 'ui-button' };
                    }
                }
                // btn_report 以外の出力ボタン
                const allBtns = document.querySelectorAll('input[type="button"], button');
                for (const btn of allBtns) {
                    const text = (btn.value || btn.textContent || '').trim();
                    if (text.includes('出力') && btn.id !== 'btn_report' && btn.offsetParent !== null) {
                        return { found: true, text: text, method: 'generic' };
                    }
                }
                return { found: false };
            }
        """)
        if found_btn.get('found'):
            break

    # 出力ボタンをクリック（JS で直接）
    page.evaluate("""
        () => {
            // 優先: ui-dialog-buttonset
            const dialogBtns = document.querySelectorAll('.ui-dialog-buttonset button');
            for (const btn of dialogBtns) {
                if (btn.textContent.includes('出力') && btn.offsetParent !== null) {
                    btn.click();
                    return 'dialog-buttonset';
                }
            }
            // 次: ui-button
            const uiBtns = document.querySelectorAll('button.ui-button');
            for (const btn of uiBtns) {
                if (btn.textContent.includes('出力') && btn.offsetParent !== null) {
                    btn.click();
                    return 'ui-button';
                }
            }
            // 最後: 一般的なボタン
            const allBtns = document.querySelectorAll('input[type="button"], button');
            for (const btn of allBtns) {
                const text = (btn.value || btn.textContent || '').trim();
                if (text.includes('出力') && btn.id !== 'btn_report' && btn.offsetParent !== null) {
                    btn.click();
                    return 'generic';
                }
            }
            return 'none';
        }
    """)
    print(f"    ✓ レポート出力開始")

    page.wait_for_timeout(3000)

    # ===== レポート生成待ち =====
    report_page = None
    for i in range(24):
        page.wait_for_timeout(5000)

        if popup_pages:
            report_page = popup_pages[-1]
            try:
                report_page.wait_for_load_state("load", timeout=120000)
            except Exception:
                pass
            # レンダリング待ち
            for j in range(12):
                report_page.wait_for_timeout(5000)
                text = report_page.evaluate("() => document.body ? document.body.innerText : ''")
                if '想定単価' in text or '利回り' in text or len(text) > 3000:
                    break
            break

        all_pages = context.pages
        if len(all_pages) > 1:
            report_page = all_pages[-1]
            try:
                report_page.wait_for_load_state("load", timeout=60000)
            except Exception:
                pass
            report_page.wait_for_timeout(5000)
            break

        if i % 4 == 3:
            print(f"      ...生成中 ({(i+1)*5}秒経過)")

    # ===== データ抽出 =====
    target = report_page if report_page else page
    try:
        report_html = target.evaluate("() => document.body ? document.body.innerHTML : ''")
        all_values = target.evaluate("""
            () => {
                let result = {};
                document.querySelectorAll('input, textarea, select').forEach(el => {
                    const id = el.id || el.name || '';
                    const val = el.value || '';
                    if (id && val) result[id] = val.substring(0, 200);
                });
                return result;
            }
        """)

        # 売買想定単価（500m以内）
        tanka_match = re.search(r'調査対象範囲の平均想定単価.*?value="([^"]+)"', report_html, re.DOTALL)
        if tanka_match:
            result['売買想定単価'] = tanka_match.group(1).strip()
        else:
            # price_meters_baibai から取得
            pm = re.search(r'class="price_meters_baibai"[^>]*value="([^"]+)"', report_html)
            if pm:
                result['売買想定単価'] = pm.group(1).strip() + ' 万円/㎡'

        # 利回り相場（500m以内）— 「調査対象範囲の利回り」行を取得
        rimawari_match = re.search(r'調査対象範囲の利回り\s*</span>\s*</th>\s*<td[^>]*>\s*([\d.]+%)', report_html, re.DOTALL)
        if not rimawari_match:
            rimawari_match = re.search(r'調査対象範囲の利回り.*?<td[^>]*>([\d.]+%)', report_html, re.DOTALL)
        if rimawari_match:
            result['利回り相場'] = rimawari_match.group(1).strip()

        # 売買想定価格
        if 'baibai_soutei_kakaku_jika' in all_values:
            result['売買想定価格'] = all_values['baibai_soutei_kakaku_jika']

        result['ステータス'] = '成功'
        print(f"    ✓ データ抽出完了")
        print(f"      売買想定単価: {result['売買想定単価']}")
        print(f"      利回り相場: {result['利回り相場']}")
        print(f"      売買想定価格: {result['売買想定価格']}")

    except Exception as e:
        result['ステータス'] = f'抽出エラー: {e}'
        print(f"    ⚠ データ抽出エラー: {e}")

    # popup ページを閉じる
    if report_page and report_page != page:
        try:
            report_page.close()
        except Exception:
            pass

    # popup イベントリスナーを解除（次の物件のために）
    page.remove_listener("popup", on_popup)

    return result


def main():
    properties = read_negative_deviation_properties()
    print(f"乖離率 < 0 の物件: {len(properties)} 件")
    for p in properties:
        print(f"  No.{p.get('No.')} | {p.get('MR乖離率')} | {p.get('建物名')}")

    if not properties:
        print("対象物件がありません。")
        return

    results = []

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()

        # ===== REBC 登录（1回のみ）=====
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
        print(f"\n✓ REBC 登录完成")

        # ===== 各物件を処理 =====
        for idx, prop in enumerate(properties, 1):
            result = process_property(page, context, prop, idx, len(properties))
            results.append(result)

        browser.close()

    # ===== 結果一覧表示 =====
    print(f"\n\n{'=' * 80}")
    print(f"  結果一覧（乖離率 < 0 の物件 — {len(results)} 件）")
    print(f"{'=' * 80}")
    print(f"{'No.':<5} {'建物名':<25} {'MR乖離率':<10} {'売買想定単価(500m)':<30} {'利回り相場(500m)':<15} {'売買想定価格':<15} {'状態':<8}")
    print(f"{'-' * 80}")
    for r in results:
        print(f"{str(r['No']):<5} {r['建物名']:<25} {r['MR乖離率']:<10} {r['売買想定単価']:<30} {r['利回り相場']:<15} {r['売買想定価格']:<15} {r['ステータス']:<8}")
    print(f"{'=' * 80}")


if __name__ == "__main__":
    print = functools.partial(print, flush=True)
    main()
