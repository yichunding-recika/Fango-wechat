from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

EXCEL_PATH = '/Users/yichunding/Desktop/Fango-wechat/REINS_売買物件_20260306.xlsx'
wb = load_workbook(EXCEL_PATH)
ws = wb.active

# 根据内容自动调整列宽
for col in range(1, ws.max_column + 1):
    max_len = 0
    col_letter = get_column_letter(col)
    for row in range(1, min(ws.max_row + 1, 100)):  # 取前100行采样
        val = ws.cell(row, col).value
        if val is not None:
            # 中文/日文字符算2个宽度
            text = str(val)
            length = sum(2 if ord(c) > 127 else 1 for c in text)
            if length > max_len:
                max_len = length
    # 设置列宽，最小8，最大40
    width = min(max(max_len + 2, 8), 40)
    ws.column_dimensions[col_letter].width = width
    print(f"  {col_letter} ({ws.cell(1, col).value}): {width}")

wb.save(EXCEL_PATH)
print("\n完了!")
