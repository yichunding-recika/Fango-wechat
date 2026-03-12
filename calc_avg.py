import re
from collections import defaultdict
from openpyxl import load_workbook

wb = load_workbook('/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx')
ws = wb.active

groups = defaultdict(list)
count = 0
total = 0

for row in range(2, ws.max_row + 1):
    date_val = str(ws.cell(row, 21).value or '').strip()
    building = str(ws.cell(row, 9).value or '').strip()
    m2_price = str(ws.cell(row, 25).value or '').strip()

    if not date_val or date_val == '-' or date_val == 'None':
        continue

    m = re.search(r'(\d{4})[年/](\d{1,2})', date_val)
    if not m:
        continue
    year, month = int(m.group(1)), int(m.group(2))
    if year < 2025 or (year == 2025 and month < 10):
        continue

    total += 1
    try:
        price = float(m2_price.replace(',', '').replace('万円', '').replace('万', ''))
        if price > 0:
            groups[building].append(price)
            count += 1
    except:
        pass

print("=== 2025年10月以降の㎡単価平均（建物名別） ===")
print(f"対象レコード: {total}件, 有効㎡単価: {count}件, 建物数: {len(groups)}")
print()
print(f"{'建物名':<30} {'件数':>4} {'平均㎡単価(万円)':>14}")
print('-' * 55)
for bldg in sorted(groups.keys(), key=lambda k: sum(groups[k])/len(groups[k]), reverse=True):
    vals = groups[bldg]
    avg = sum(vals) / len(vals)
    print(f"{bldg:<30} {len(vals):>4} {avg:>14.2f}")
