from openpyxl import load_workbook
from openpyxl.styles import Border, Side, Alignment

MR_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'
REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'

# 1) MR文件：将レイズビル高田馬場从主シート移到未検索物件シート
wb_mr = load_workbook(MR_PATH)
ws_main = wb_mr.active
ws_no = wb_mr["未検索物件"]

thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

# 从主シート找到レイズビル高田馬場的REINS数据（取第一行即可）
reins_data = None
for row in range(2, ws_main.max_row + 1):
    building = str(ws_main.cell(row, 9).value or '').strip()
    if building == 'レイズビル高田馬場':
        reins_data = [ws_main.cell(row, c).value for c in range(1, 21)]  # 前20列
        break

# 添加到未検索物件シート
if reins_data:
    new_row = ws_no.max_row + 1
    for col in range(1, 21):
        cell = ws_no.cell(row=new_row, column=col, value=reins_data[col - 1])
        cell.border = thin_border
        cell.alignment = Alignment(vertical="center")
    print(f"未検索物件シートに追加: レイズビル高田馬場 (行{new_row})")

# 主シートからレイズビル高田馬場の行を削除（下から削除）
deleted = 0
for row in range(ws_main.max_row, 1, -1):
    building = str(ws_main.cell(row, 9).value or '').strip()
    if building == 'レイズビル高田馬場':
        ws_main.delete_rows(row)
        deleted += 1

print(f"主シートから削除: {deleted}行")

wb_mr.save(MR_PATH)

# 2) REINS文件のレイズビル高田馬場のMR値も確認・クリア
wb = load_workbook(REINS_PATH)
ws = wb.active
headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
building_col = headers.index('建物名') + 1
mr_col = headers.index('MR履歴㎡単価(万円)') + 1
dev_col = headers.index('偏离率') + 1

for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, building_col).value or '').strip()
    if building == 'レイズビル高田馬場':
        mr_val = ws.cell(row, mr_col).value
        dev_val = ws.cell(row, dev_col).value
        print(f"REINSファイル: レイズビル高田馬場 MR={mr_val}, 偏离率={dev_val} → 既に空のはず")

wb.save(REINS_PATH)

# 確認
print(f"\n--- 確認 ---")
wb_mr2 = load_workbook(MR_PATH)
ws_m = wb_mr2.active
ws_n = wb_mr2["未検索物件"]
main_buildings = set()
for row in range(2, ws_m.max_row + 1):
    b = str(ws_m.cell(row, 9).value or '').strip()
    main_buildings.add(b)
print(f"主シート: {ws_m.max_row - 1}行, {len(main_buildings)}建物")
print(f"未検索物件: {ws_n.max_row - 1}件")
print(f"レイズビル高田馬場 in 主シート: {'レイズビル高田馬場' in main_buildings}")
