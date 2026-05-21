"""检查最新生成目录中的文件"""
import sys, os
os.environ['PYTHONIOENCODING'] = 'utf-8'
from openpyxl import load_workbook
from pathlib import Path

base = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260407_210926")
print("=== 上传目录中的文件 ===")
for f in base.iterdir():
    print(f"  {f.name}")

# 检查是否有模板文件
for f in base.iterdir():
    if '模板' in f.name or f.suffix == '.xlsx':
        print(f"\n=== 检查 {f.name} ===")
        wb = load_workbook(str(f))
        ws = wb.active
        print(f"  Sheet名: {ws.title}")
        print(f"  Row 1: {ws.cell(1,1).value}")
        print(f"  Row 3: {[ws.cell(3,c).value for c in range(1,6)]}")
        print(f"  Row 5: {[ws.cell(5,c).value for c in range(1,6)]}")
        print(f"  Row 6: {[ws.cell(6,c).value for c in range(1,16)]}")
        wb.close()
