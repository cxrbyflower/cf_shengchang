"""调试脚本：直接运行生成流程，不经过 Streamlit"""
import sys
import os
import time
import traceback
from pathlib import Path

# 设置 UTF-8 输出
os.environ['PYTHONIOENCODING'] = 'utf-8'

sys.path.insert(0, str(Path(__file__).parent))

# 使用最新输出目录的文件
base_dir = Path(r"C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system\outputs\gen_20260411_124143")

# 找生产单和模板
files = list(base_dir.iterdir())
prod_file = None
tmpl_file = None
for f in files:
    name = f.name
    if name.endswith('.xlsx') and '模板' not in name:
        prod_file = str(f)
    elif '模板' in name:
        tmpl_file = str(f)

print(f"生产单: {prod_file}")
print(f"模板: {tmpl_file}")
print(f"输出目录: {base_dir / 'result'}")
print("---")

if not prod_file or not tmpl_file:
    print("ERROR: 找不到生产单或模板文件!")
    for f in files:
        print(f"  {f.name}")
    sys.exit(1)

# 直接调用 run_generation
from core.excel_generator import run_generation

start = time.time()
try:
    output_files, logs = run_generation(
        production_file=prod_file,
        template_file=tmpl_file,
        output_dir=str(base_dir / "result"),
        generation_count=1,
    )
    elapsed = time.time() - start
    print(f"\n=== 耗时: {elapsed:.2f}秒 ===")
    print(f"\n=== 日志 ===")
    for log in logs:
        # 替换 emoji 避免 GBK 编码错误
        safe_log = log.encode('gbk', errors='replace').decode('gbk')
        print(safe_log)
    print(f"\n=== 输出文件 ({len(output_files)}) ===")
    for f in output_files:
        print(f"  {f}")
except Exception as e:
    elapsed = time.time() - start
    print(f"\n!!! 异常 ({elapsed:.2f}秒) !!!")
    print(traceback.format_exc())
