from openpyxl import load_workbook

REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
wb = load_workbook(REINS_PATH)
ws = wb.active

headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]

print("スカイフォレストレジデンス関連の行:")
for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, 11).value or '').strip()  # 建物名
    if 'スカイフォレスト' in building:
        print(f"\n行{row}:")
        for col in range(1, ws.max_column + 1):
            print(f"  {headers[col-1]}: {ws.cell(row, col).value}")

print("\n\n偏离率=-12.79%の行:")
for row in range(2, ws.max_row + 1):
    dev = str(ws.cell(row, 8).value or '').strip()  # 偏离率
    if dev == '-12.79%':
        print(f"\n行{row}:")
        for col in range(1, ws.max_column + 1):
            print(f"  {headers[col-1]}: {ws.cell(row, col).value}")
