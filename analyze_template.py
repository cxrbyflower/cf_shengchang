"""分析模板结构"""
import sys, os
os.environ['PYTHONIOENCODING'] = 'utf-8'
from openpyxl import load_workbook
from pathlib import Path

tmpl = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260407_194934\模板.xlsx")
wb = load_workbook(str(tmpl))
ws = wb.active
print(f"模板: rows={ws.max_row}, cols={ws.max_column}")
print(f"合并区域数: {len(ws.merged_cells.ranges)}")
for mr in ws.merged_cells.ranges:
    print(f"  {mr}")
print(f"行高数: {len(ws.row_dimensions)}")
print(f"列宽数: {len(ws.column_dimensions)}")
