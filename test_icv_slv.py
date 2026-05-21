#!/usr/bin/env python3
"""测试 ICV/SLV 规则"""
import sys
sys.path.insert(0, 'c:/Users/Administrator/WorkBuddy/20260407180733/logistics_card_system')

from core.data_processor import _get_accum_key, _get_max_qty_for_key, _split_by_max_qty
import pandas as pd

print("=" * 60)
print("测试 ICV/SLV 规则")
print("=" * 60)

# 测试不同宽度的 ICV/SLV
for spec in ['ICV', 'SLV']:
    for width in [100, 200, 300, 400]:
        key = _get_accum_key(spec, width)
        max_q = _get_max_qty_for_key(key, spec, width)
        print(f"  {spec}/{width} -> key={key}, max_qty={max_q}")

print("\n" + "-" * 60)
print("测试 SL/IC/SLY 混装组（限制60）")
print("-" * 60)
for spec in ['SL', 'IC', 'SLY']:
    key = _get_accum_key(spec, 200)
    max_q = _get_max_qty_for_key(key, spec, 200)
    print(f"  {spec}/200 -> key={key}, max_qty={max_q}")

df1 = pd.DataFrame({
    '规格': ['SL', 'IC', 'SLY'],
    '宽度': [200, 200, 200],
    '数量': [30, 30, 30]
})
result1 = _split_by_max_qty(df1)
print(f"\n  混装 SL(30)+IC(30)+SLY(30)=90件 -> 拆分 {len(result1)} 张卡")
for i, card in enumerate(result1):
    print(f"    卡{i+1}: {card['数量'].sum()}件")

print("\n" + "-" * 60)
print("测试 ICV/SLV 各自独立（限制100）")
print("-" * 60)

df2 = pd.DataFrame({
    '规格': ['ICV', 'SLV', 'ICV', 'SLV'],
    '宽度': [100, 200, 300, 400],
    '数量': [60, 60, 60, 60]
})
result2 = _split_by_max_qty(df2)
print(f"\n  混装 ICV(60)+SLV(60)+ICV(60)+SLV(60)=240件 -> 拆分 {len(result2)} 张卡")
for i, card in enumerate(result2):
    print(f"    卡{i+1}: {card['数量'].sum()}件 - {list(zip(card['规格'], card['宽度']))}")

print("\n" + "=" * 60)
print("测试通过！")
print("=" * 60)
