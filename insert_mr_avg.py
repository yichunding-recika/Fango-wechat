from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
MR_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'

# 1) 从MR文件读取建物別平均㎡単価
wb_mr = load_workbook(MR_PATH)
ws_avg = wb_mr["建物別平均㎡単価(2025.10~)"]

avg_map = {}
for row in range(2, ws_avg.max_row + 1):
    building = str(ws_avg.cell(row, 2).value or '').strip()  # 建物名
    avg_val = ws_avg.cell(row, 4).value                       # 平均㎡単価
    if building and avg_val is not None:
        avg_map[building] = avg_val

print(f"平均㎡単価データ: {len(avg_map)}建物")

# 2) 打开REINS文件
wb = load_workbook(REINS_PATH)
ws = wb.active

# 确认当前列
headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
print(f"現在の列: {headers}")

# 找到㎡単価和坪単価的列
m2_col = None
tsubo_col = None
building_col = None
for i, h in enumerate(headers, 1):
    if h == '㎡単価':
        m2_col = i
    if h == '坪単価':
        tsubo_col = i
    if h == '建物名':
        building_col = i

print(f"㎡単価: 列{m2_col}, 坪単価: 列{tsubo_col}, 建物名: 列{building_col}")

# 3) 在㎡単価と坪単価の間に新列を挿入（㎡単価の右隣 = tsubo_colの位置に挿入）
insert_col = m2_col + 1  # ㎡単価の右に挿入
ws.insert_cols(insert_col)

# 样式
blue_fill = PatternFill(start_color="2E6DA4", end_color="2E6DA4", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=10)
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

# 写表头
cell = ws.cell(row=1, column=insert_col, value="MR履歴㎡単価(万円)")
cell.font = header_font
cell.fill = blue_fill
cell.alignment = header_align
cell.border = thin_border

# 建物名列号可能因插入而偏移
if building_col >= insert_col:
    building_col += 1

# 4) 匹配建物名，填入平均㎡単価
matched = 0
for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, building_col).value or '').strip()
    cell = ws.cell(row=row, column=insert_col)
    cell.border = thin_border
    cell.alignment = Alignment(horizontal="center", vertical="center")

    if building in avg_map:
        cell.value = avg_map[building]
        matched += 1

# 列宽
from openpyxl.utils import get_column_letter
ws.column_dimensions[get_column_letter(insert_col)].width = 18

wb.save(REINS_PATH)

# 确认结果
new_headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
print(f"\n完了!")
print(f"新列挿入位置: 列{insert_col} ({get_column_letter(insert_col)})")
print(f"マッチ成功: {matched}/{ws.max_row - 1}件")
print(f"\n更新後の列:")
for i, h in enumerate(new_headers, 1):
    print(f"  {i}: {h}")
