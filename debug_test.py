"""调试脚本：直接测试生成流程，定位卡住的位置"""
import sys
import time
import traceback
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

# 找到用户上传的文件（在outputs目录或者最近修改的xlsx）
import glob
import os

# 在整个项目目录下找xlsx文件
project_dir = Path(__file__).parent
xlsx_files = list(project_dir.rglob("*.xlsx"))
print(f"找到 {len(xlsx_files)} 个xlsx文件：")
for f in xlsx_files:
    stat = f.stat()
    print(f"  {f} ({stat.st_size/1024:.1f}KB, 修改于 {time.strftime('%H:%M:%S', time.localtime(stat.st_mtime))})")

# 找生产单和模板（通常用户上传的两个xlsx）
if len(xlsx_files) < 2:
    print("错误：至少需要2个xlsx文件（生产单 + 模板）")
    sys.exit(1)

# 按修改时间排序，取最新的两个
xlsx_files.sort(key=lambda f: f.stat().st_mtime, reverse=True)
production_file = str(xlsx_files[0])
template_file = str(xlsx_files[1])

print(f"\n使用生产单: {xlsx_files[0].name}")
print(f"使用模板: {xlsx_files[1].name}")

# 逐步执行
from core.data_processor import read_production_order, process_data, sort_and_split_groups, build_sheet_metadata

print("\n=== Step 1: 读取生产单 ===")
t0 = time.time()
df = read_production_order(production_file)
print(f"  耗时: {time.time()-t0:.2f}s, 共 {len(df)} 条数据")
print(f"  列名: {list(df.columns)}")

print("\n=== Step 2: 处理数据 ===")
t0 = time.time()
processed_df = process_data(df)
print(f"  耗时: {time.time()-t0:.2f}s")

print("\n=== Step 3: 分组排序 ===")
t0 = time.time()
groups = sort_and_split_groups(processed_df)
total_sheets = sum(len(v) for v in groups.values())
print(f"  耗时: {time.time()-t0:.2f}s, 共 {total_sheets} 个sheet")

print("\n=== Step 4: 构建元数据 ===")
t0 = time.time()
sheet_metas = build_sheet_metadata(groups, 1)
total_files = sheet_metas[-1]['total_files'] if sheet_metas else 0
print(f"  耗时: {time.time()-t0:.2f}s, 将生成 {total_files} 个文件")

# 打印每个sheet的数据行数
for meta in sheet_metas:
    df_sheet = meta['sheet_df']
    print(f"  Sheet: {meta['group_key']} -> 文件{meta['file_idx']}, 行数={len(df_sheet)}")

print("\n=== Step 5: 生成Excel ===")
t0 = time.time()
try:
    from core.excel_generator import generate_logistics_cards
    output_dir = str(project_dir / "outputs")
    os.makedirs(output_dir, exist_ok=True)

    output_files = generate_logistics_cards(
        production_df=processed_df,
        template_path=template_file,
        output_dir=output_dir,
        sheet_metadata_list=sheet_metas,
        generation_count=1,
    )
    print(f"  总耗时: {time.time()-t0:.2f}s")
    for f in output_files:
        fpath = Path(f)
        print(f"  ✅ {fpath.name} ({fpath.stat().st_size/1024:.1f}KB)")
except Exception as e:
    print(f"  ❌ 错误: {e}")
    traceback.print_exc()

print("\n=== 完成 ===")
