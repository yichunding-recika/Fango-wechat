from openpyxl import load_workbook

# 检查MR文件中的平均㎡単価sheet
MR_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'
wb_mr = load_workbook(MR_PATH)
ws_avg = wb_mr["建物別平均㎡単価(2025.10~)"]

print("建物別平均㎡単価一覧:")
for row in range(2, ws_avg.max_row + 1):
    no = ws_avg.cell(row, 1).value
    building = ws_avg.cell(row, 2).value
    count = ws_avg.cell(row, 3).value
    avg = ws_avg.cell(row, 4).value
    print(f"  {no}: {building} -> {avg}")

# 检查REINS文件中所有建物名和对应的MR值
REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
wb = load_workbook(REINS_PATH)
ws = wb.active

print("\nREINS全物件のMR履歴㎡単価:")
for row in range(2, ws.max_row + 1):
    no = ws.cell(row, 1).value
    building = str(ws.cell(row, 11).value or '').strip()
    mr_val = ws.cell(row, 7).value
    dev = ws.cell(row, 8).value
    print(f"  No.{no}: {building} -> MR={mr_val}, 偏离率={dev}")
