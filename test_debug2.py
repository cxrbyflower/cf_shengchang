import openpyxl
import sys
sys.path.insert(0, '.')

from core.excel_generator import generate_packing_record_table

# 测试读取两个文件
packing_file = r'D:/Desktop/生产项目/44444/广东阳春城央花园38#(楼面)铝件免拼清单2025.10.10.xlsx'
logistics_card_files = [r'D:/Desktop/生产项目/44444/物流卡_01.xlsx']

# 读取物流卡 - 模拟代码中的读取逻辑
def normalize_template(s):
    if not s:
        return ''
    result = []
    for char in s:
        code = ord(char)
        if code == 0x3000:
            result.append(' ')
        elif 0xFF01 <= code <= 0xFF5E:
            result.append(chr(code - 0xFEE0))
        else:
            result.append(char)
    return ''.join(result).replace(' ', '').replace('\t', '').replace('\n', '').replace('\r', '')

def split_chinese_alpha(s):
    chinese_part = ''
    alpha_part = ''
    for char in s:
        if '\u4e00' <= char <= '\u9fff':
            chinese_part += char
        else:
            alpha_part += char
    return chinese_part, alpha_part

def templates_match(template_a, template_b):
    chinese_a, alpha_a = split_chinese_alpha(template_a)
    chinese_b, alpha_b = split_chinese_alpha(template_b)
    
    if not (chinese_a and alpha_a) and not (chinese_b and alpha_b):
        return template_a == template_b
    
    chinese_match = (chinese_a == chinese_b) or (not chinese_a) or (not chinese_b)
    alpha_match = (alpha_a == alpha_b) or (not alpha_a) or (not alpha_b)
    
    return chinese_match and alpha_match

# 读取物流卡数据
logistics_card_rows = []
for file_path in logistics_card_files:
    wb_card = openpyxl.load_workbook(file_path, data_only=True)
    for sheet_idx, sheet in enumerate(wb_card.worksheets):
        # 查找规格名称列
        spec_name_col = None
        for row in range(1, 15):
            for col in range(1, 15):
                cell_value = sheet.cell(row=row, column=col).value
                if cell_value and ('规格名称' in str(cell_value) or '模板编号' in str(cell_value)):
                    spec_name_col = col
                    break
            if spec_name_col:
                break
        
        if not spec_name_col:
            continue
        
        # 读取数据行
        for row_in_card in range(spec_name_col + 1, sheet.max_row + 1):
            val = sheet.cell(row=row_in_card, column=spec_name_col).value
            if val:
                card_template_no_original = str(val).strip()
                card_template_no = normalize_template(card_template_no_original)
                
                if 'BB' in card_template_no or '锁' in card_template_no or '条' in card_template_no:
                    print(f"[CARD] Sheet {sheet_idx}, Row {row_in_card}: {repr(card_template_no)}")

# 读取打包清单数据
wb = openpyxl.load_workbook(packing_file, data_only=True)
ws = wb.active

# 查找模板编号列
template_no_col = None
data_start_row = None
for row in range(1, 20):
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=row, column=col).value
        if val and '模板编号' in str(val):
            template_no_col = col
            data_start_row = row + 1
            break
    if template_no_col:
        break

print(f"\n[PACKING] template_no_col={template_no_col}, data_start_row={data_start_row}")

# 收集打包清单数据
packing_rows_info = []
for row_idx in range(data_start_row, ws.max_row + 1):
    val = ws.cell(row=row_idx, column=template_no_col).value
    if val:
        template_no_a = normalize_template(str(val))
        if template_no_a and ('BB' in template_no_a or '锁' in template_no_a or '条' in template_no_a):
            packing_rows_info.append((row_idx, template_no_a))
            print(f"[PACKING] Row {row_idx}: {repr(template_no_a)}")

print(f"\n[TEST] Testing match between packing and card:")
for row_idx, template_a in packing_rows_info:
    print(f"  Packing row {row_idx}: {repr(template_a)}")
    # 假设物流卡有 BB锁条
    card_val = 'BB锁条'
    normalized_card = normalize_template(card_val)
    match = templates_match(template_a, normalized_card)
    print(f"    Card value: {repr(normalized_card)}")
    print(f"    Match result: {match}")
