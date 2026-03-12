import re
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

EXCEL_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'

wb = load_workbook(EXCEL_PATH)
ws = wb.active

# 按建物名分组，筛选2025/10以降，计算MR㎡単価平均
groups = defaultdict(list)

for row in range(2, ws.max_row + 1):
    date_val = str(ws.cell(row, 21).value or '').strip()   # MR販売年月
    building = str(ws.cell(row, 9).value or '').strip()    # 建物名
    m2_price = str(ws.cell(row, 25).value or '').strip()   # MR㎡単価(万円)

    if not date_val or not building:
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

# 创建新sheet
if "建物別平均㎡単価(2025.10~)" in wb.sheetnames:
    del wb["建物別平均㎡単価(2025.10~)"]

ws2 = wb.create_sheet("建物別平均㎡単価(2025.10~)")

# 样式
orange_fill = PatternFill(start_color="E67E22", end_color="E67E22", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=11)
header_align = Alignment(horizontal="center", vertical="center")
center_align = Alignment(horizontal="center", vertical="center")
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

# 表头
summary_headers = ["No.", "建物名", "対象件数(2025/10~)", "平均㎡単価(万円)"]
for col, h in enumerate(summary_headers, 1):
    cell = ws2.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = orange_fill
    cell.alignment = header_align
    cell.border = thin_border

# 按平均㎡単価降序排列
sorted_buildings = sorted(groups.keys(), key=lambda k: sum(groups[k]) / len(groups[k]), reverse=True)

for i, bldg in enumerate(sorted_buildings, 1):
    vals = groups[bldg]
    avg = round(sum(vals) / len(vals), 2)
    row = i + 1

    ws2.cell(row=row, column=1, value=i).border = thin_border
    ws2.cell(row=row, column=1).alignment = center_align

    ws2.cell(row=row, column=2, value=bldg).border = thin_border

    ws2.cell(row=row, column=3, value=len(vals)).border = thin_border
    ws2.cell(row=row, column=3).alignment = center_align

    ws2.cell(row=row, column=4, value=avg).border = thin_border
    ws2.cell(row=row, column=4).alignment = center_align

# 列宽
ws2.column_dimensions['A'].width = 5
ws2.column_dimensions['B'].width = 35
ws2.column_dimensions['C'].width = 18
ws2.column_dimensions['D'].width = 18
ws2.freeze_panes = "A2"

wb.save(EXCEL_PATH)

print(f"完了! シート「建物別平均㎡単価(2025.10~)」追加: {len(sorted_buildings)}建物")
print(f"\n{'No.':<4} {'建物名':<30} {'件数':>6} {'平均㎡単価':>10}")
print("-" * 55)
for i, bldg in enumerate(sorted_buildings, 1):
    vals = groups[bldg]
    avg = round(sum(vals) / len(vals), 2)
    print(f"{i:<4} {bldg:<30} {len(vals):>6} {avg:>10.2f}")
