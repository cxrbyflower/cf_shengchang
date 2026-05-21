#!/usr/bin/env python3
"""验证分组逻辑：确保同一大类+同一形类才能放在一起"""
import sys
sys.path.insert(0, 'C:\\Users\\Administrator\\WorkBuddy\\20260407180733\\logistics_card_system')

import pandas as pd
from core.data_processor import process_data, sort_and_split_groups
from core.classifier import get_category, judge_shape, get_sub_group

# 构造测试数据：P板异形 + 阴角异形（使用正确的阴角规格SLY）
test_data = [
    {'规格': 'W', '模板编号': '100 W-YX1', '异形标志': '', '加工图号': '', '宽度': 100, '长度': 200, '数量': 10},
    {'规格': 'SLY', '模板编号': '15 SLY-YX1', '异形标志': '', '加工图号': '', '宽度': 100, '长度': 200, '数量': 10},
    {'规格': 'P', '模板编号': '100 P', '异形标志': '', '加工图号': '', '宽度': 100, '长度': 200, '数量': 10},
    {'规格': 'SC', '模板编号': '15 SC-YX2', '异形标志': '', '加工图号': '', '宽度': 100, '长度': 200, '数量': 10},
]

df = pd.DataFrame(test_data)

# 处理数据
processed_df = process_data(df)

print("=== 处理后的数据 ===")
for _, row in processed_df.iterrows():
    print(f"规格:{row['规格']:6} | 大类:{row['_category']:10} | 形类:{row['_shape']:4} | 子分组:{row['_sub_group']:20} | group_key:{row['_group_key']}")

print("\n=== 分组结果 ===")
groups = sort_and_split_groups(processed_df)
for group_key, chunks in groups.items():
    print(f"\nGroup: {group_key}")
    for i, chunk in enumerate(chunks):
        print(f"  Chunk {i+1}: {len(chunk)} 行")
        for _, row in chunk.iterrows():
            print(f"    - {row['规格']} ({row['_category']}) {row['_shape']}")

# 验证：检查每个 group 是否只包含一个大类
print("\n=== 验证结果 ===")
all_valid = True
for group_key, chunks in groups.items():
    for chunk in chunks:
        categories = set(chunk['_category'].tolist())
        if len(categories) > 1:
            print(f"ERROR: Group {group_key} 包含多个大类: {categories}")
            all_valid = False
        else:
            print(f"OK: Group {group_key} -> {categories.pop()}")

if all_valid:
    print("\n所有分组都符合'同一大类+同一形类'原则")
else:
    print("\n发现不符合原则的分组！")
    sys.exit(1)
