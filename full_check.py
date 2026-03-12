import re
from openpyxl import load_workbook

REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
MR_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'

print("=" * 80)
print("【1】REINS_売買物件_20260306.xlsx 検査")
print("=" * 80)

wb = load_workbook(REINS_PATH)
ws = wb.active

headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
print(f"シート名: {ws.title}")
print(f"列数: {ws.max_column}, 行数: {ws.max_row}")
print(f"列: {headers}")

# 列位置
m2_col = headers.index('㎡単価') + 1
mr_col = headers.index('MR履歴㎡単価(万円)') + 1
dev_col = headers.index('偏离率') + 1
building_col = headers.index('建物名') + 1

print(f"\n--- チェック項目 ---")

# A) No.列が1から連番か
errors_no = []
for row in range(2, ws.max_row + 1):
    expected = row - 1
    actual = ws.cell(row, 1).value
    if actual != expected:
        errors_no.append(f"行{row}: No.={actual}, 期待={expected}")
print(f"\n[A] No.連番チェック: {'OK' if not errors_no else f'NG ({len(errors_no)}件)'}")
for e in errors_no[:5]:
    print(f"  {e}")

# B) 偏离率の並び順（昇順、空値は末尾）
errors_sort = []
prev_dev = None
prev_was_none = False
for row in range(2, ws.max_row + 1):
    dev_str = ws.cell(row, dev_col).value
    building = ws.cell(row, building_col).value
    if dev_str is None:
        prev_was_none = True
        continue
    if prev_was_none:
        errors_sort.append(f"行{row}: 空値の後にデータあり ({building}: {dev_str})")
    try:
        dev_num = float(str(dev_str).replace('%', ''))
        if prev_dev is not None and dev_num < prev_dev:
            errors_sort.append(f"行{row}: {dev_num}% < 前行{prev_dev}% (降順になっている)")
        prev_dev = dev_num
    except:
        errors_sort.append(f"行{row}: 偏离率の値が不正: {dev_str}")
print(f"\n[B] 偏离率ソートチェック: {'OK' if not errors_sort else f'NG ({len(errors_sort)}件)'}")
for e in errors_sort[:5]:
    print(f"  {e}")

# C) MR履歴㎡単価と建物名のマッチング正確性
wb_mr = load_workbook(MR_PATH)
ws_avg = wb_mr["建物別平均㎡単価(2025.10~)"]
avg_map = {}
for row in range(2, ws_avg.max_row + 1):
    building = str(ws_avg.cell(row, 2).value or '').strip()
    avg_val = ws_avg.cell(row, 4).value
    if building:
        avg_map[building] = avg_val

errors_match = []
for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, building_col).value or '').strip()
    mr_val = ws.cell(row, mr_col).value

    if building in avg_map:
        expected_mr = avg_map[building]
        if mr_val != expected_mr:
            errors_match.append(f"行{row}: {building} MR={mr_val}, 期待={expected_mr}")
    else:
        if mr_val is not None:
            errors_match.append(f"行{row}: {building} はMR未検索だがMR={mr_val}")

print(f"\n[C] MR履歴マッチングチェック: {'OK' if not errors_match else f'NG ({len(errors_match)}件)'}")
for e in errors_match[:10]:
    print(f"  {e}")

# D) 偏离率の計算チェック
errors_calc = []
for row in range(2, ws.max_row + 1):
    mr_val = ws.cell(row, mr_col).value
    m2_val = ws.cell(row, m2_col).value
    dev_str = ws.cell(row, dev_col).value
    building = ws.cell(row, building_col).value

    if mr_val is None:
        if dev_str is not None:
            errors_calc.append(f"行{row}: {building} MR空なのに偏离率={dev_str}")
        continue

    if dev_str is None:
        errors_calc.append(f"行{row}: {building} MR={mr_val}なのに偏离率が空")
        continue

    try:
        m2_price = float(str(m2_val).replace(',', '').replace('万円', '').replace('万', ''))
        mr_price = float(mr_val)
        expected_dev = round((m2_price - mr_price) / mr_price * 100, 2)
        actual_dev = float(str(dev_str).replace('%', ''))
        if abs(expected_dev - actual_dev) > 0.01:
            errors_calc.append(f"行{row}: {building} 計算値={expected_dev}%, 実際={actual_dev}%")
    except Exception as ex:
        errors_calc.append(f"行{row}: {building} 計算エラー: {ex}")

print(f"\n[D] 偏离率計算チェック: {'OK' if not errors_calc else f'NG ({len(errors_calc)}件)'}")
for e in errors_calc[:10]:
    print(f"  {e}")

# E) 未検索物件が正しく空かチェック
no_mr_buildings = {'オープンレジデンシア高田馬場', 'ザ・パークハウス山吹神楽坂', 'スカイフォレストレジデンス',
                   'ストーク四谷', 'デュオ・スカーラ新宿Ⅱ', 'パークシティ高田馬場サウスレジデンス',
                   'フォルム内藤町', 'メゾンドール高田馬場\u3000５パ', '富久クロスコンフォートタワー',
                   '東建ニューハイツ市ヶ谷', '東新宿レジデンシャルタワー９階', '極光マンション', 'レイズビル高田馬場'}
errors_empty = []
for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, building_col).value or '').strip()
    mr_val = ws.cell(row, mr_col).value
    if building in no_mr_buildings and mr_val is not None:
        errors_empty.append(f"行{row}: {building} は未検索だがMR={mr_val}")

print(f"\n[E] 未検索物件の空値チェック: {'OK' if not errors_empty else f'NG ({len(errors_empty)}件)'}")
for e in errors_empty:
    print(f"  {e}")

print("\n" + "=" * 80)
print("【2】REINS_売買物件_20260306_MR.xlsx 検査")
print("=" * 80)

print(f"シート一覧: {wb_mr.sheetnames}")

# F) 主シート
ws_main = wb_mr.active
main_headers = [ws_main.cell(1, c).value for c in range(1, ws_main.max_column + 1)]
print(f"\n[F] 主シート「{ws_main.title}」: {ws_main.max_row - 1}行, {ws_main.max_column}列")
print(f"  列: {main_headers}")

# 主シートに未検索建物が混入していないか
main_buildings = set()
for row in range(2, ws_main.max_row + 1):
    b = str(ws_main.cell(row, 9).value or '').strip()
    main_buildings.add(b)
mixed_in = main_buildings & no_mr_buildings
print(f"  建物数: {len(main_buildings)}")
if mixed_in:
    print(f"  NG: 未検索建物が混入: {mixed_in}")
else:
    print(f"  OK: 未検索建物の混入なし")

# G) 未検索物件シート
ws_no = wb_mr["未検索物件"]
print(f"\n[G] 未検索物件シート: {ws_no.max_row - 1}件")
no_buildings = set()
for row in range(2, ws_no.max_row + 1):
    b = str(ws_no.cell(row, 9).value or '').strip()
    no_buildings.add(b)
    print(f"  {b}")
missing = no_mr_buildings - {'レイズビル高田馬場'} - no_buildings
extra = no_buildings - no_mr_buildings
if missing:
    print(f"  NG: 不足建物: {missing}")
if extra:
    print(f"  NG: 余分な建物: {extra}")
if not missing and not extra:
    print(f"  OK: 12建物正確")

# H) 建物別平均㎡単価シート
print(f"\n[H] 建物別平均㎡単価シート: {ws_avg.max_row - 1}建物")
print(f"  OK" if ws_avg.max_row - 1 == 28 else f"  NG: {ws_avg.max_row - 1}建物 (期待28)")

print("\n" + "=" * 80)
print("検査完了")
print("=" * 80)
