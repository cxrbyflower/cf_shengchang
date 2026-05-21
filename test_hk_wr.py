"""
测试香港项目 WR 独立分组逻辑
"""
import sys
sys.path.insert(0, r'D:\flower_dev\shengchang\02\20260407180733\logistics_card_system')

import pandas as pd
from core.data_processor import process_data

# 模拟香港项目数据：WR 和 W 混在 P板 大类
test_data = [
    {'序号': '1', '类型': 'P板', '模板编号': 'TEMP-001', '宽度': 100, '规格': 'WR', '长度': 200, '异形标志': '', '单件面积': 0.1, '数量': 5, '面积': 0.5, '加工图号': ''},
    {'序号': '2', '类型': 'P板', '模板编号': 'TEMP-002', '宽度': 100, '规格': 'WR', '长度': 200, '异形标志': '', '单件面积': 0.1, '数量': 3, '面积': 0.3, '加工图号': ''},
    {'序号': '3', '类型': 'P板', '模板编号': 'TEMP-003', '宽度': 100, '规格': 'W', '长度': 200, '异形标志': '', '单件面积': 0.1, '数量': 8, '面积': 0.8, '加工图号': ''},
    {'序号': '4', '类型': 'P板', '模板编号': 'TEMP-004', '宽度': 100, '规格': 'W', '长度': 200, '异形标志': 'YX', '单件面积': 0.1, '数量': 4, '面积': 0.4, '加工图号': ''},
]

df = pd.DataFrame(test_data)

# 测试1：香港项目（is_hk_project=True）
print("=== 测试1：香港项目 is_hk_project=True ===")
result_hk = process_data(df.copy(), is_hk_project=True)
print("分组键分布：")
for key, cnt in result_hk.groupby('_group_key').size().items():
    print(f"  {key}: {cnt} 条")
print("\nWR 行的 _sub_group 分布：")
wr_rows = result_hk[result_hk['规格'].astype(str).str.strip().str.upper() == 'WR']
for key, cnt in wr_rows.groupby('_sub_group').size().items():
    print(f"  {key}: {cnt} 条")
print("\nW 行的 _sub_group 分布：")
w_rows = result_hk[result_hk['规格'].astype(str).str.strip().str.upper() == 'W']
for key, cnt in w_rows.groupby('_sub_group').size().items():
    print(f"  {key}: {cnt} 条")

# 测试2：非香港项目（is_hk_project=False）
print("\n=== 测试2：非香港项目 is_hk_project=False ===")
result_normal = process_data(df.copy(), is_hk_project=False)
print("分组键分布：")
for key, cnt in result_normal.groupby('_group_key').size().items():
    print(f"  {key}: {cnt} 条")
print("\nWR 行的 _sub_group 分布：")
wr_rows2 = result_normal[result_normal['规格'].astype(str).str.strip().str.upper() == 'WR']
for key, cnt in wr_rows2.groupby('_sub_group').size().items():
    print(f"  {key}: {cnt} 条")

# 验证：香港项目中 WR 应该单独分组
print("\n=== 验证结果 ===")
hk_wr_groups = wr_rows.groupby('_sub_group').size()
hk_wr_group_keys = list(hk_wr_groups.index)
print(f"香港项目 WR 分组键: {hk_wr_group_keys}")
assert any('wr_hk' in k for k in hk_wr_group_keys), f"FAIL: 香港项目 WR 未独立分组！分组键: {hk_wr_group_keys}"
print("[PASS] 香港项目 WR 已独立分组")

normal_wr_groups = wr_rows2.groupby('_sub_group').size()
normal_wr_group_keys = list(normal_wr_groups.index)
print(f"非香港项目 WR 分组键: {normal_wr_group_keys}")
assert not any('wr_hk' in k for k in normal_wr_group_keys), f"FAIL: 非香港项目 WR 不应该有 wr_hk 分组！"
print("[PASS] 非香港项目 WR 未独立分组（符合预期）")

print("\n[ALL PASS] 所有测试通过！")
