from openpyxl import load_workbook

EXCEL_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
wb = load_workbook(EXCEL_PATH)
ws = wb.active

# 确认当前列
print("当前列:")
headers = []
for c in range(1, ws.max_column + 1):
    h = ws.cell(1, c).value
    headers.append(h)
    print(f"  {c}: {h}")

# 要删除的列名
to_delete = ["MR販売年月", "MR販売価格(万円)", "MR坪単価(万円)", "MR㎡単価(万円)", "MR所在階", "MR間取り", "MR専有面積"]

# 从右往左删除（避免列号偏移）
cols_to_del = []
for col in range(1, ws.max_column + 1):
    h = ws.cell(1, col).value
    if h in to_delete:
        cols_to_del.append((col, h))

cols_to_del.sort(reverse=True)
for col, h in cols_to_del:
    print(f"削除: 列{col} [{h}]")
    ws.delete_cols(col)

wb.save(EXCEL_PATH)

# 确认结果
print(f"\n削除後: {ws.max_column}列")
for c in range(1, ws.max_column + 1):
    print(f"  {c}: {ws.cell(1, c).value}")
