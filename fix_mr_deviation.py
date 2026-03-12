from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
MR_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306_MR.xlsx'

# 1) 从MR文件读取建物別平均㎡単価
wb_mr = load_workbook(MR_PATH)
ws_avg = wb_mr["建物別平均㎡単価(2025.10~)"]

avg_map = {}
for row in range(2, ws_avg.max_row + 1):
    building = str(ws_avg.cell(row, 2).value or '').strip()
    avg_val = ws_avg.cell(row, 4).value
    if building and avg_val is not None:
        avg_map[building] = avg_val

print(f"平均㎡単価データ: {len(avg_map)}建物")

# 2) 打开REINS文件，确认列结构
wb = load_workbook(REINS_PATH)
ws = wb.active

headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
print("列結構:")
for i, h in enumerate(headers, 1):
    print(f"  {i}: {h}")

# 找到各列位置
m2_col = headers.index('㎡単価') + 1
mr_col = headers.index('MR履歴㎡単価(万円)') + 1
dev_col = headers.index('偏离率') + 1
building_col = headers.index('建物名') + 1

print(f"\n㎡単価: 列{m2_col}, MR履歴: 列{mr_col}, 偏离率: 列{dev_col}, 建物名: 列{building_col}")

# 3) 重新匹配并计算
matched = 0
calculated = 0
for row in range(2, ws.max_row + 1):
    building = str(ws.cell(row, building_col).value or '').strip()

    # 重写MR履歴㎡単価
    mr_cell = ws.cell(row=row, column=mr_col)
    dev_cell = ws.cell(row=row, column=dev_col)

    if building in avg_map:
        mr_val = avg_map[building]
        mr_cell.value = mr_val
        matched += 1

        # 计算偏离率
        m2_val = ws.cell(row, m2_col).value
        try:
            m2_price = float(str(m2_val).replace(',', '').replace('万円', '').replace('万', ''))
            deviation = round((m2_price - mr_val) / mr_val * 100, 2)
            dev_cell.value = f"{deviation}%"
            calculated += 1
        except:
            dev_cell.value = None
    else:
        mr_cell.value = None
        dev_cell.value = None

wb.save(REINS_PATH)

print(f"\n修正完了!")
print(f"  MRマッチ: {matched}/49件")
print(f"  偏离率計算: {calculated}/49件")

# 确认结果
print(f"\n全物件確認:")
for row in range(2, ws.max_row + 1):
    no = ws.cell(row, 1).value
    building = str(ws.cell(row, building_col).value or '').strip()
    mr = ws.cell(row, mr_col).value
    dev = ws.cell(row, dev_col).value
    print(f"  No.{no}: {building} -> MR={mr}, 偏离率={dev}")
