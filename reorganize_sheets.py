from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from copy import copy

EXCEL_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'

wb = load_workbook(EXCEL_PATH)
ws = wb.active

# 样式
red_fill = PatternFill(start_color="C0392B", end_color="C0392B", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=10)
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

# 读取所有数据行，区分有MR数据和无MR数据
max_col = ws.max_column
headers = [ws.cell(1, c).value for c in range(1, max_col + 1)]

mr_rows = []      # 有MR数据的行
no_mr_rows = []   # 无MR数据的行（MR販売年月为"-"或空）

for row in range(2, ws.max_row + 1):
    date_val = str(ws.cell(row, 21).value or '').strip()  # MR販売年月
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

    if date_val == '-' or date_val == '' or date_val == 'None':
        no_mr_rows.append((row_data, row_styles))
    else:
        mr_rows.append((row_data, row_styles))

print(f"MRデータあり: {len(mr_rows)}行")
print(f"MRデータなし: {len(no_mr_rows)}行")

# 去重：无MR数据的行中，按建物名去重（同一建物可能有多行REINS记录）
seen_buildings = set()
unique_no_mr = []
for data, styles in no_mr_rows:
    bldg = str(data[8] or '').strip()  # 建物名 col9 -> index 8
    # 保留所有行（不同物件号）
    unique_no_mr.append((data, styles))

# 1) 清空主sheet，只保留有MR数据的行
# 删除所有数据行
for row in range(ws.max_row, 1, -1):
    ws.delete_rows(row)

# 重写有MR数据的行
for i, (data, styles) in enumerate(mr_rows):
    row = i + 2
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col, value=data[col - 1])
        s = styles[col - 1]
        cell.font = s['font']
        cell.fill = s['fill']
        cell.alignment = s['alignment']
        cell.border = s['border']

print(f"主シート更新: ヘッダー+{len(mr_rows)}行")

# 2) 创建「未検索物件」sheet
if "未検索物件" in wb.sheetnames:
    del wb["未検索物件"]

ws_no = wb.create_sheet("未検索物件")

# 只写REINS的20列（不需要MR列）
reins_col_count = 20
for col in range(1, reins_col_count + 1):
    cell = ws_no.cell(row=1, column=col, value=headers[col - 1])
    cell.font = header_font
    cell.fill = red_fill
    cell.alignment = header_align
    cell.border = thin_border

for i, (data, styles) in enumerate(unique_no_mr):
    row = i + 2
    for col in range(1, reins_col_count + 1):
        cell = ws_no.cell(row=row, column=col, value=data[col - 1])
        cell.border = thin_border
        cell.alignment = Alignment(vertical="center")

# 列宽（复用主sheet的设置）
col_widths = [5, 16, 12, 12, 10, 10, 10, 25, 22, 8, 8, 8, 8, 8, 10, 18, 10, 16, 20, 14]
for i, w in enumerate(col_widths, 1):
    col_letter = chr(64 + i) if i <= 26 else chr(64 + (i - 1) // 26) + chr(64 + (i - 1) % 26 + 1)
    ws_no.column_dimensions[col_letter].width = w

ws_no.freeze_panes = "A2"

# 统计未検索物件的建物
no_mr_buildings = set()
for data, _ in unique_no_mr:
    bldg = str(data[8] or '').strip()
    if bldg:
        no_mr_buildings.add(bldg)

wb.save(EXCEL_PATH)
print(f"\n完了!")
print(f"  主シート「REINS物件+MR販売履歴」: {len(mr_rows)}行（MRデータあり）")
print(f"  新シート「未検索物件」: {len(unique_no_mr)}行（{len(no_mr_buildings)}建物）")
print(f"\n未検索建物一覧:")
for b in sorted(no_mr_buildings):
    count = sum(1 for d, _ in unique_no_mr if str(d[8] or '').strip() == b)
    print(f"  {b} ({count}件)")
