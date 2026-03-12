from openpyxl import load_workbook

EXCEL_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'

wb = load_workbook(EXCEL_PATH)
ws = wb.active

# 找到「MR平均㎡単価(2025/10~)(万円)」列
target_col = None
for col in range(1, ws.max_column + 1):
    h = ws.cell(1, col).value
    if h and '平均' in str(h) and '㎡単価' in str(h):
        target_col = col
        print(f"列{col}: {h} → 削除")
        break

if target_col:
    ws.delete_cols(target_col)
    print(f"削除完了")
else:
    print("該当列が見つかりません")

# 删除「建物別平均㎡単価」sheet
if "建物別平均㎡単価" in wb.sheetnames:
    del wb["建物別平均㎡単価"]
    print("シート「建物別平均㎡単価」削除完了")

wb.save(EXCEL_PATH)

# 确认
headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
print(f"\n現在の列数: {ws.max_column}")
for i, h in enumerate(headers, 1):
    print(f"  {i}: {h}")
print(f"シート一覧: {wb.sheetnames}")
