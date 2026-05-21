"""性能测试：对比优化前后的耗时"""
import sys, os, time
os.environ['PYTHONIOENCODING'] = 'utf-8'
sys.path.insert(0, '.')
from pathlib import Path

base_dir = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260407_194934")
files = list(base_dir.iterdir())
prod_file = tmpl_file = None
for f in files:
    if f.name.endswith('.xlsx') and '模板' not in f.name:
        prod_file = str(f)
    elif '模板' in f.name:
        tmpl_file = str(f)

out_dir = str(base_dir / "result2")

from core.excel_generator import run_generation

start = time.time()
output_files, logs = run_generation(
    production_file=prod_file,
    template_file=tmpl_file,
    output_dir=out_dir,
    generation_count=1,
)
elapsed = time.time() - start

print(f"耗时: {elapsed:.2f} 秒")
print(f"生成文件数: {len(output_files)}")
for log in logs:
    safe = log.encode('gbk', errors='replace').decode('gbk')
    print(safe)
