"""分析数据量"""
import sys, os
os.environ['PYTHONIOENCODING'] = 'utf-8'
sys.path.insert(0, '.')
from core.data_processor import read_production_order, process_data, sort_and_split_groups, build_sheet_metadata
from pathlib import Path

base_dir = Path('outputs/gen_20260407_194934')
files = list(base_dir.iterdir())
prod_file = tmpl_file = None
for f in files:
    if f.name.endswith('.xlsx') and '模板' not in f.name:
        prod_file = str(f)
    elif '模板' in f.name:
        tmpl_file = str(f)

df = read_production_order(prod_file)
print(f'生产单行数: {len(df)}')

processed = process_data(df)
print(f'处理后行数: {len(processed)}')

groups = sort_and_split_groups(processed)
total_sheets = sum(len(v) for v in groups.values())
print(f'Sheet数: {total_sheets}')

metas = build_sheet_metadata(groups, 1)
total_files = metas[-1]['total_files']
print(f'文件数: {total_files}')

for meta in metas:
    df_sheet = meta['sheet_df']
    gk = meta['group_key']
    fi = meta['file_idx']
    si = meta['sheet_idx']
    print(f'  file={fi} sheet={si} rows={len(df_sheet)} group={gk}')
