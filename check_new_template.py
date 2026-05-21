"""详细检查当前使用的模板"""
import sys, os
os.environ['PYTHONIOENCODING'] = 'utf-8'
from openpyxl import load_workbook
from pathlib import Path

tmpl = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260407_210926\模板.xlsx")
wb = load_workbook(str(tmpl))
ws = wb.active

print(f"总行数: {ws.max_row}, 总列数: {ws.max_column}")
print(f"\n=== 合并区域 ===")
for mr in ws.merged_cells.ranges:
    print(f"  {mr}")

print(f"\n=== 前10行逐格内容 ===")
for r in range(1, 11):
    print(f"\nRow {r}:")
    for c in range(1, 17):
        cell = ws.cell(row=r, column=c)
        v = cell.value
        is_merged = isinstance(cell, type(ws.cell(1,1)))
        try:
            from openpyxl.cell.cell import MergedCell
            is_merged = isinstance(cell, MergedCell)
        except:
            pass
        if v is not None or is_merged:
            merged_tag = " [MERGED]" if is_merged else ""
            print(f"  Col {c}: {repr(v)}{merged_tag}")

print(f"\n=== 行高 ===")
for r in range(1, 10):
    dim = ws.row_dimensions.get(r)
    h = dim.height if dim else 'N/A'
    print(f"  Row {r}: h={h}")
