from openpyxl import load_workbook
from copy import copy

REINS_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
wb = load_workbook(REINS_PATH)
ws = wb.active

max_col = ws.max_column
deviation_col = 8  # 偏离率是第8列

# 读取所有数据行（含样式）
rows_data = []
for row in range(2, ws.max_row + 1):
    data = []
    styles = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        data.append(cell.value)
        styles.append({
            'font': copy(cell.font),
            'fill': copy(cell.fill),
            'alignment': copy(cell.alignment),
            'border': copy(cell.border),
        })
    # 解析偏离率数值
    dev_val = data[deviation_col - 1]
    if dev_val and str(dev_val).replace('%', '').strip():
        try:
            dev_num = float(str(dev_val).replace('%', '').strip())
        except:
            dev_num = None
    else:
        dev_num = None
    rows_data.append((dev_num, data, styles))

# 排序：有值的从小到大，空值排最后
rows_with = [(d, data, styles) for d, data, styles in rows_data if d is not None]
rows_without = [(d, data, styles) for d, data, styles in rows_data if d is None]
rows_with.sort(key=lambda x: x[0])
sorted_rows = rows_with + rows_without

# 重写数据行
for i, (dev_num, data, styles) in enumerate(sorted_rows):
    row = i + 2
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col, value=data[col - 1])
        s = styles[col - 1]
        cell.font = s['font']
        cell.fill = s['fill']
        cell.alignment = s['alignment']
        cell.border = s['border']

wb.save(REINS_PATH)

print(f"完了! {len(sorted_rows)}件を偏离率の昇順でソート")
print(f"  偏离率あり: {len(rows_with)}件")
print(f"  偏离率なし: {len(rows_without)}件（末尾に配置）")
print(f"\n上位5件:")
for i, (d, data, _) in enumerate(sorted_rows[:5]):
    print(f"  {data[10]}: ㎡単価={data[5]}, MR={data[6]}, 偏离率={data[7]}")
print(f"\n末尾3件:")
for i, (d, data, _) in enumerate(sorted_rows[-3:]):
    print(f"  {data[10]}: ㎡単価={data[5]}, MR={data[6]}, 偏离率={data[7]}")
