"""详细检查模板和生成的文件前8行"""
import sys, os
os.environ['PYTHONIOENCODING'] = 'utf-8'
from openpyxl import load_workbook
from pathlib import Path

tmpl = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260407_194934\模板.xlsx")
out = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260407_210926\result\物流卡_01.xlsx")

for label, fpath in [("模板", tmpl), ("生成文件", out)]:
    wb = load_workbook(str(fpath))
    ws = wb.active
    print(f"\n{'='*60}")
    print(f"  {label}: {ws.title}")
    print(f"  总行数={ws.max_row}, 总列数={ws.max_column}")
    print(f"  合并区域: {len(ws.merged_cells.ranges)}")
    for mr in ws.merged_cells.ranges:
        print(f"    {mr}")
    print()
    
    for r in range(1, 9):
        vals = []
        for c in range(1, 16):
            cell = ws.cell(row=r, column=c)
            v = cell.value
            if v is not None:
                vals.append(f"{c}:{v}")
        height = ws.row_dimensions.get(r)
        h = height.height if height else 'N/A'
        if not vals:
            vals = ['(空)']
        print(f"  Row {r} (h={h}): {vals}")
    wb.close()
