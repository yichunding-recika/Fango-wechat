from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from copy import copy
from collections import defaultdict

EXCEL_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'

wb = load_workbook(EXCEL_PATH)
ws = wb.active

max_col = ws.max_column
headers = [ws.cell(1, c).value for c in range(1, max_col + 1)]

# 先统计哪些建物在MR上有数据（至少有一行MR販売年月不为"-"）
buildings_with_mr = set()
for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, 9).value or '').strip()
    date_val = str(ws.cell(row, 21).value or '').strip()
    if building and date_val and date_val != '-' and date_val != 'None':
        buildings_with_mr.add(building)

print(f"MRデータありの建物: {len(buildings_with_mr)}")

# 全建物
all_buildings = set()
for row in range(2, ws.max_row + 1):
    b = str(ws.cell(row, 9).value or '').strip()
    if b:
        all_buildings.add(b)

no_mr_buildings = all_buildings - buildings_with_mr
print(f"MRデータなしの建物: {len(no_mr_buildings)}")
for b in sorted(no_mr_buildings):
    print(f"  - {b}")

# 读取所有行数据
mr_rows = []
no_mr_rows = []

for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, 9).value or '').strip()
    row_data = []
    row_styles = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        row_data.append(cell.value)
        row_styles.append({
            'font': copy(cell.font),
            'fill': copy(cell.fill),
            'alignment': copy(cell.alignment),
            'border': copy(cell.border),
        })

    if building in no_mr_buildings:
        no_mr_rows.append((row_data, row_styles))
    else:
        # 有MR数据的建物：保留MR有数据的行，跳过"-"行
        date_val = str(ws.cell(row, 21).value or '').strip()
        if date_val and date_val != '-' and date_val != 'None':
            mr_rows.append((row_data, row_styles))

print(f"\n主シート保留: {len(mr_rows)}行")
print(f"未検索シート: {len(no_mr_rows)}行")

# 样式
red_fill = PatternFill(start_color="C0392B", end_color="C0392B", fill_type="solid")
green_fill = PatternFill(start_color="4A7A3D", end_color="4A7A3D", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=10)
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

# 1) 清空主sheet，重写有MR数据的行
for row in range(ws.max_row, 1, -1):
    ws.delete_rows(row)

for i, (data, styles) in enumerate(mr_rows):
    row = i + 2
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col, value=data[col - 1])
        s = styles[col - 1]
        cell.font = s['font']
        cell.fill = s['fill']
        cell.alignment = s['alignment']
        cell.border = s['border']

# 2) 创建/重建「未検索物件」sheet
if "未検索物件" in wb.sheetnames:
    del wb["未検索物件"]

ws_no = wb.create_sheet("未検索物件")

# 只写REINS的20列
reins_col_count = 20
for col in range(1, reins_col_count + 1):
    cell = ws_no.cell(row=1, column=col, value=headers[col - 1])
    cell.font = header_font
    cell.fill = red_fill
    cell.alignment = header_align
    cell.border = thin_border

for i, (data, styles) in enumerate(no_mr_rows):
    row = i + 2
    for col in range(1, reins_col_count + 1):
        cell = ws_no.cell(row=row, column=col, value=data[col - 1])
        cell.border = thin_border
        cell.alignment = Alignment(vertical="center")

col_widths = [5, 16, 12, 12, 10, 10, 10, 25, 22, 8, 8, 8, 8, 8, 10, 18, 10, 16, 20, 14]
for i, w in enumerate(col_widths, 1):
    col_letter = chr(64 + i) if i <= 26 else chr(64 + (i - 1) // 26) + chr(64 + (i - 1) % 26 + 1)
    ws_no.column_dimensions[col_letter].width = w

ws_no.freeze_panes = "A2"

wb.save(EXCEL_PATH)
print(f"\n完了!")
print(f"  主シート「REINS物件+MR販売履歴」: {len(mr_rows)}行（MRデータあり）")
print(f"  新シート「未検索物件」: {len(no_mr_rows)}行（{len(no_mr_buildings)}建物）")
