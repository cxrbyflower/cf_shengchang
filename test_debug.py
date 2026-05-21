import openpyxl

# 模拟代码中的读取逻辑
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

# 读取物流卡
wb1 = openpyxl.load_workbook(r'D:/Desktop/生产项目/44444/物流卡_01.xlsx')
for sheet_idx, sheet_name in enumerate(wb1.sheetnames):
    sheet = wb1[sheet_name]
    # 查找规格名称列
    spec_name_col = None
    for row in range(1, 15):
        for col in range(1, 15):
            val = sheet.cell(row=row, column=col).value
            if val and ('规格名称' in str(val) or '模板编号' in str(val)):
                spec_name_col = col
                break
        if spec_name_col:
            break

    if not spec_name_col:
        continue

    # 读取第8行数据
    row_in_card = 8
    val = sheet.cell(row=row_in_card, column=spec_name_col).value
    if val:
        card_template_no_original = str(val).strip()
        card_template_no = normalize_template(card_template_no_original)
        print(f'Sheet [{sheet_idx}] {sheet_name}: original={repr(val)}, original_str={repr(card_template_no_original)}, normalized={repr(card_template_no)}')

# 读取打包清单
wb2 = openpyxl.load_workbook(r'D:/Desktop/生产项目/44444/广东阳春城央花园38#(楼面)铝件免拼清单2025.10.10.xlsx')
ws2 = wb2.active
# 找模板编号列
template_col = None
for row in range(1, 20):
    for col in range(1, ws2.max_column + 1):
        val = ws2.cell(row=row, column=col).value
        if val and '模板编号' in str(val):
            template_col = col
            break
    if template_col:
        break

if template_col:
    # 找第1945行
    val = ws2.cell(row=1945, column=template_col).value
    if val:
        template_a_original = str(val).strip()
        template_a = normalize_template(template_a_original)
        print(f'Packing row 1945: original={repr(val)}, original_str={repr(template_a_original)}, normalized={repr(template_a)}')

# 测试切割函数
def split_chinese_alpha(s):
    chinese_part = ''
    alpha_part = ''
    for char in s:
        if '\u4e00' <= char <= '\u9fff':
            chinese_part += char
        else:
            alpha_part += char
    return chinese_part, alpha_part

# 测试匹配
card_key = normalize_template('BB锁条')
packing_key = normalize_template('BB锁条')
print('')
print(f'Card key: {repr(card_key)}')
print(f'Packing key: {repr(packing_key)}')
print(f'Are they equal? {card_key == packing_key}')

ch1, al1 = split_chinese_alpha(card_key)
ch2, al2 = split_chinese_alpha(packing_key)
print(f'Card: chinese={repr(ch1)}, alpha={repr(al1)}')
print(f'Packing: chinese={repr(ch2)}, alpha={repr(al2)}')
