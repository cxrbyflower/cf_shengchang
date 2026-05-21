import openpyxl

# 读取打包清单，检查列索引
packing_file = r'D:/Desktop/生产项目/44444/广东阳春城央花园38#(楼面)铝件免拼清单2025.10.10.xlsx'
wb = openpyxl.load_workbook(packing_file, data_only=True)
ws = wb.active

print(f"Sheet max_row: {ws.max_row}, max_column: {ws.max_column}")

# 查找表头
print("\n=== Header row scan ===")
for row in range(1, 15):
    row_data = []
    for col in range(1, min(10, ws.max_column + 1)):
        val = ws.cell(row=row, column=col).value
        if val:
            row_data.append(f"col{col}={repr(val)}")
    if row_data:
        print(f"Row {row}: {', '.join(row_data)}")

# 查找模板编号列的详细信息
print("\n=== Looking for '模板编号' column ===")
template_no_col = None
data_start_row = None
for row in range(1, 20):
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=row, column=col).value
        if val and '模板编号' in str(val):
            template_no_col = col
            data_start_row = row + 1
            print(f"Found '模板编号' at row={row}, col={col}")
            print(f"Data starts from row {data_start_row}")
            break
    if template_no_col:
        break

# 检查第1945行的数据
if template_no_col:
    print(f"\n=== Row 1945 data ===")
    for col in range(1, min(10, ws.max_column + 1)):
        val = ws.cell(row=1945, column=col).value
        if val:
            print(f"  col{col}: {repr(val)}")
