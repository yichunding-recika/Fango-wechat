import re
from openpyxl import load_workbook

wb = load_workbook('/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx')
ws = wb.active

print("クリオラベルヴィ市ヶ谷 の全MRデータ:")
print(f"{'行':>5} {'MR販売年月':<14} {'MR販売価格':<14} {'MR坪単価':<12} {'MR㎡単価':<12}")
print("-" * 60)

count = 0
for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, 9).value or '').strip()
    if building == 'クリオラベルヴィ市ヶ谷':
        date_val = str(ws.cell(row, 21).value or '').strip()   # MR販売年月
        price = str(ws.cell(row, 23).value or '').strip()      # MR販売価格
        tsubo = str(ws.cell(row, 24).value or '').strip()      # MR坪単価
        m2 = str(ws.cell(row, 25).value or '').strip()         # MR㎡単価
        print(f"{row:>5} {date_val:<14} {price:<14} {tsubo:<12} {m2:<12}")
        count += 1

        # 2025/10以降かチェック
        match = re.search(r'(\d{4})[年/](\d{1,2})', date_val)
        if match:
            y, mo = int(match.group(1)), int(match.group(2))
            is_recent = y > 2025 or (y == 2025 and mo >= 10)
            if is_recent:
                print(f"       ↑ 2025/10以降 → 平均計算対象")

print(f"\n合計: {count}件")
