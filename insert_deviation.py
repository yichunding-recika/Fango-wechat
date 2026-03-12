from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
wb = load_workbook(REINS_PATH)
ws = wb.active

# 确认当前列
headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
print("現在の列:", headers)

# 找到相关列
mr_col = None
tsubo_col = None
m2_col = None
for i, h in enumerate(headers, 1):
    if h == 'MR履歴㎡単価(万円)':
        mr_col = i
    if h == '坪単価':
        tsubo_col = i
    if h == '㎡単価':
        m2_col = i

print(f"㎡単価: 列{m2_col}, MR履歴㎡単価: 列{mr_col}, 坪単価: 列{tsubo_col}")

# 在MR履歴㎡単価と坪単価の間に挿入
insert_col = mr_col + 1
ws.insert_cols(insert_col)

# 插入后㎡単価列号不变（在insert_col之前），MR列号也不变
# 样式
blue_fill = PatternFill(start_color="2E6DA4", end_color="2E6DA4", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=10)
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

# 写表头
cell = ws.cell(row=1, column=insert_col, value="偏离率")
cell.font = header_font
cell.fill = blue_fill
cell.alignment = header_align
cell.border = thin_border

# 计算偏离率
calculated = 0
for row in range(2, ws.max_row + 1):
    cell = ws.cell(row=row, column=insert_col)
    cell.border = thin_border
    cell.alignment = Alignment(horizontal="center", vertical="center")

    mr_val = ws.cell(row, mr_col).value
    m2_val = ws.cell(row, m2_col).value

    if mr_val is None or mr_val == '' or m2_val is None or m2_val == '':
        continue

    try:
        mr_price = float(str(mr_val).replace(',', '').replace('万円', '').replace('万', ''))
        m2_price = float(str(m2_val).replace(',', '').replace('万円', '').replace('万', ''))
        if mr_price > 0:
            deviation = round((m2_price - mr_price) / mr_price * 100, 2)
            cell.value = f"{deviation}%"
            calculated += 1
    except:
        pass

ws.column_dimensions[get_column_letter(insert_col)].width = 12

wb.save(REINS_PATH)

new_headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
print(f"\n完了! 偏离率計算: {calculated}/{ws.max_row - 1}件")
print(f"\n更新後の列:")
for i, h in enumerate(new_headers, 1):
    print(f"  {i}: {h}")
