"""检查最新生成的物流卡第5-10行内容"""
import sys, os
os.environ['PYTHONIOENCODING'] = 'utf-8'
from openpyxl import load_workbook
from pathlib import Path

f = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260407_210926\result\物流卡_01.xlsx")
wb = load_workbook(str(f))
ws = wb.worksheets[0]

print(f"Sheet: {ws.title}")
print(f"总行数: {ws.max_row}")
print()

print("=== 第5-12行内容 ===")
for r in range(5, 13):
    vals = []
    for c in range(1, 16):
        cell = ws.cell(row=r, column=c)
        v = cell.value
        if v is not None:
            vals.append(f"{c}:{v}")
    if not vals:
        vals = ['(空)']
    print(f"Row {r}: {vals}")
