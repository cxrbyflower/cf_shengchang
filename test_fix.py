"""测试动态表头检测 + 生成"""
import sys, os
os.environ['PYTHONIOENCODING'] = 'utf-8'
sys.path.insert(0, '.')
import time
from pathlib import Path

from core.excel_generator import run_generation

base = Path(r"outputs/gen_20260407_210926")
files = list(base.iterdir())
prod_file = tmpl_file = None
for f in files:
    if f.name.endswith('.xlsx') and '模板' not in f.name and f.is_file():
        prod_file = str(f)
    elif '模板' in f.name and f.is_file():
        tmpl_file = str(f)

print(f"生产单: {prod_file}")
print(f"模板: {tmpl_file}")

out_dir = str(base / "result_test")
os.makedirs(out_dir, exist_ok=True)

t0 = time.time()
output_files, logs = run_generation(
    production_file=prod_file,
    template_file=tmpl_file,
    output_dir=out_dir,
    generation_count=1,
)
elapsed = time.time() - t0

for log in logs:
    safe = log.encode('gbk', errors='replace').decode('gbk')
    print(safe)
print(f"\n耗时: {elapsed:.1f}秒")

# 验证第一个文件的表头行
from openpyxl import load_workbook
if output_files:
    f = output_files[0]
    wb = load_workbook(f)
    ws = wb.worksheets[0]
    print(f"\n=== 验证 {Path(f).name} ===")
    print(f"  Row 6: {[ws.cell(6,c).value for c in range(1,16)]}")
    print(f"  Row 7: {[ws.cell(7,c).value for c in range(1,16)]}")
    print(f"  Row 8: {[ws.cell(8,c).value for c in range(1,16)]}")
    print(f"  Row 9: {[ws.cell(9,c).value for c in range(1,16)]}")
    wb.close()
