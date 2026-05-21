"""检查模板第6-8行的内容"""
import sys, os
os.environ['PYTHONIOENCODING'] = 'utf-8'
from openpyxl import load_workbook
from pathlib import Path

tmpl = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260407_194934\模板.xlsx")
wb = load_workbook(str(tmpl))
ws = wb.active

print("=== 模板前10行内容 ===")
for r in range(1, 11):
    vals = []
    for c in range(1, 16):
        cell = ws.cell(row=r, column=c)
        v = cell.value
        if v is not None:
            vals.append(f"{c}:{v}")
    print(f"Row {r}: {vals}")
