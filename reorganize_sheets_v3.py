from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from copy import copy

MR_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'
REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'

# 1) 从MR文件中获取有MR数据的建物名列表
wb_mr = load_workbook(MR_PATH)
ws_mr = wb_mr.active
max_col_mr = ws_mr.max_column
headers_mr = [ws_mr.cell(1, c).value for c in range(1, max_col_mr + 1)]

buildings_in_mr = set()
for row in range(2, ws_mr.max_row + 1):
    building = str(ws_mr.cell(row, 9).value or '').strip()
    if building:
        buildings_in_mr.add(building)

print(f"MRファイル中の建物: {len(buildings_in_mr)}")

# 2) 从原始REINS文件获取全部49条物件
wb_reins = load_workbook(REINS_PATH)
ws_reins = wb_reins.active
reins_headers = [ws_reins.cell(1, c).value for c in range(1, 21)]  # 前20列

all_reins = []
for row in range(2, ws_reins.max_row + 1):
    data = []
    for col in range(1, 21):
        data.append(ws_reins.cell(row, col).value)
    building = str(data[8] or '').strip()  # 建物名是第9列
    all_reins.append((building, data))

print(f"REINS全物件: {len(all_reins)}件")

# 3) 找出不在MR数据中的物件（按建物名判断）
no_mr_properties = []
no_mr_buildings = set()
for building, data in all_reins:
    if building not in buildings_in_mr:
        no_mr_properties.append(data)
        no_mr_buildings.add(building)

print(f"MR未検索物件: {len(no_mr_properties)}件（{len(no_mr_buildings)}建物）")
for b in sorted(no_mr_buildings):
    count = sum(1 for bldg, _ in all_reins if bldg == b)
    print(f"  - {b} ({count}件)")

# 4) MR主シートから未検索建物の行を削除（既に削除済みのはず、確認）
rows_to_keep = []
for row in range(2, ws_mr.max_row + 1):
    building = str(ws_mr.cell(row, 9).value or '').strip()
    if building not in no_mr_buildings:
        row_data = []
        row_styles = []
        for col in range(1, max_col_mr + 1):
            cell = ws_mr.cell(row, col)
            row_data.append(cell.value)
            row_styles.append({
                'font': copy(cell.font),
                'fill': copy(cell.fill),
                'alignment': copy(cell.alignment),
                'border': copy(cell.border),
            })
        rows_to_keep.append((row_data, row_styles))

print(f"\n主シート保留: {len(rows_to_keep)}行")

# 清空主sheet数据行，重写
for row in range(ws_mr.max_row, 1, -1):
    ws_mr.delete_rows(row)

for i, (data, styles) in enumerate(rows_to_keep):
    row = i + 2
    for col in range(1, max_col_mr + 1):
        cell = ws_mr.cell(row=row, column=col, value=data[col - 1])
        s = styles[col - 1]
        cell.font = s['font']
        cell.fill = s['fill']
        cell.alignment = s['alignment']
        cell.border = s['border']

# 5) 创建「未検索物件」sheet
if "未検索物件" in wb_mr.sheetnames:
    del wb_mr["未検索物件"]

ws_no = wb_mr.create_sheet("未検索物件")

red_fill = PatternFill(start_color="C0392B", end_color="C0392B", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=10)
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

for col in range(1, 21):
    cell = ws_no.cell(row=1, column=col, value=reins_headers[col - 1])
    cell.font = header_font
    cell.fill = red_fill
    cell.alignment = header_align
    cell.border = thin_border

for i, data in enumerate(no_mr_properties):
    row = i + 2
    for col in range(1, 21):
        cell = ws_no.cell(row=row, column=col, value=data[col - 1])
        cell.border = thin_border
        cell.alignment = Alignment(vertical="center")

col_widths = [5, 16, 12, 12, 10, 10, 10, 25, 22, 8, 8, 8, 8, 8, 10, 18, 10, 16, 20, 14]
for i, w in enumerate(col_widths, 1):
    col_letter = chr(64 + i) if i <= 26 else chr(64 + (i - 1) // 26) + chr(64 + (i - 1) % 26 + 1)
    ws_no.column_dimensions[col_letter].width = w

ws_no.freeze_panes = "A2"

wb_mr.save(MR_PATH)
print(f"\n完了!")
print(f"  主シート「REINS物件+MR販売履歴」: {len(rows_to_keep)}行")
print(f"  新シート「未検索物件」: {len(no_mr_properties)}件（{len(no_mr_buildings)}建物）")
