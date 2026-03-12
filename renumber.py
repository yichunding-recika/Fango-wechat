from openpyxl import load_workbook

REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
wb = load_workbook(REINS_PATH)
ws = wb.active

for row in range(2, ws.max_row + 1):
    ws.cell(row=row, column=1, value=row - 1)

wb.save(REINS_PATH)
print(f"完了! No.1〜{ws.max_row - 1} に再編番")
