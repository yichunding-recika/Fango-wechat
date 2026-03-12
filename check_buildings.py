import re
from collections import defaultdict
from openpyxl import load_workbook

wb = load_workbook('/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx')
ws = wb.active

# 全建物名を収集
all_buildings = set()
buildings_with_mr = defaultdict(list)  # MRデータありの建物
buildings_after_202510 = defaultdict(list)  # 2025/10以降ありの建物

for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, 9).value or '').strip()
    date_val = str(ws.cell(row, 21).value or '').strip()  # MR販売年月
    m2_price = str(ws.cell(row, 25).value or '').strip()

    if not building:
        continue
    all_buildings.add(building)

    if date_val and date_val != '-' and date_val != 'None':
        buildings_with_mr[building].append(date_val)

        m = re.search(r'(\d{4})[年/](\d{1,2})', date_val)
        if m:
            year, month = int(m.group(1)), int(m.group(2))
            if year > 2025 or (year == 2025 and month >= 10):
                buildings_after_202510[building].append(date_val)

print(f"REINS全建物数: {len(all_buildings)}")
print(f"MRデータありの建物数: {len(buildings_with_mr)}")
print(f"2025/10以降データありの建物数: {len(buildings_after_202510)}")

# MRデータなしの建物
no_mr = all_buildings - set(buildings_with_mr.keys())
print(f"\n--- MRデータなし ({len(no_mr)}建物) ---")
for b in sorted(no_mr):
    print(f"  {b}")

# MRデータあり但2025/10以降なしの建物
mr_but_no_recent = set(buildings_with_mr.keys()) - set(buildings_after_202510.keys())
print(f"\n--- MRデータあり・2025/10以降なし ({len(mr_but_no_recent)}建物) ---")
for b in sorted(mr_but_no_recent):
    dates = buildings_with_mr[b]
    print(f"  {b} ({len(dates)}件, 例: {dates[0]}~{dates[-1]})")
