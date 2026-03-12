import re
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

EXCEL_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'

wb = load_workbook(EXCEL_PATH)
ws = wb.active

print(f"行数: {ws.max_row}, 列数: {ws.max_column}")
headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
for i, h in enumerate(headers, 1):
    print(f"  {i}: {h}")

# 1) 建物名別に2025年10月以降の㎡単価平均を計算
groups = defaultdict(list)

for row in range(2, ws.max_row + 1):
    date_val = str(ws.cell(row, 21).value or '').strip()  # MR販売年月
    building = str(ws.cell(row, 9).value or '').strip()    # 建物名
    m2_price = str(ws.cell(row, 25).value or '').strip()   # MR㎡単価(万円)

    if not date_val or date_val == '-' or date_val == 'None':
        continue

    m = re.search(r'(\d{4})[年/](\d{1,2})', date_val)
    if not m:
        continue
    year, month = int(m.group(1)), int(m.group(2))
    if year < 2025 or (year == 2025 and month < 10):
        continue

    try:
        price = float(m2_price.replace(',', '').replace('万円', '').replace('万', ''))
        if price > 0:
            groups[building].append(price)
    except:
        pass

# 平均値を計算
avg_map = {}
for bldg, vals in groups.items():
    avg_map[bldg] = round(sum(vals) / len(vals), 2)

print(f"\n平均値計算完了: {len(avg_map)} 建物")

# 2) 新しい列を追加
new_col = ws.max_column + 1
header_text = "MR平均㎡単価(2025/10~)(万円)"

# ヘッダースタイル
orange_fill = PatternFill(start_color="E67E22", end_color="E67E22", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=10)
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

cell = ws.cell(row=1, column=new_col, value=header_text)
cell.font = header_font
cell.fill = orange_fill
cell.alignment = header_align
cell.border = thin_border

# 3) 各行に建物名の平均値を書き込む
filled = 0
for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, 9).value or '').strip()
    avg_val = avg_map.get(building)
    cell = ws.cell(row=new_col, column=new_col)
    if avg_val is not None:
        cell.value = avg_val
        filled += 1
    else:
        cell.value = "-"
    cell.border = thin_border
    cell.alignment = Alignment(horizontal="center", vertical="center")

# 列幅設定
col_letter = chr(64 + new_col) if new_col <= 26 else chr(64 + (new_col - 1) // 26) + chr(64 + (new_col - 1) % 26 + 1)
ws.column_dimensions[col_letter].width = 18

wb.save(EXCEL_PATH)
print(f"\n完了! 列{new_col}({col_letter})に「{header_text}」を追加")
print(f"  値あり: {filled}行, 値なし(-): {ws.max_row - 1 - filled}行")
