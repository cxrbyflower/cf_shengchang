"""
物流卡 Excel 生成器
- 复制模板文件
- 保留表头/表尾格式
- 插入数据行（如超出尾部则提前复制空行）
- 填充编号、份数
"""
import os
import sys
import copy
import shutil
import math
import re
from pathlib import Path

import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font, numbers
from openpyxl.cell.cell import MergedCell
import pandas as pd

# Windows 编码兼容：禁用所有 print 输出
def _safe_print(msg):
    """安全打印，避免 Windows 编码问题"""
    pass  # 完全禁用

print = _safe_print

# 调试用：使用 stderr 输出，不受 print 禁用影响
def _debug_print(msg):
    """调试打印，使用 stderr"""
    import sys
    sys.stderr.write(f"[DEBUG] {msg}\n")
    sys.stderr.flush()


# ============================================================
# 全局辅助函数
# ============================================================
def _safe_str(s):
    """安全字符串转换，用于避免Windows控制台打印特殊字符导致的错误"""
    if s is None:
        return ''
    return str(s).encode('utf-8', errors='replace').decode('utf-8', errors='replace')


# ============================================================
# 列位置映射（1-indexed）
# ============================================================
# 物流卡列映射（无空列）
# A:序号 | B:规格名称 | C:宽度 | D:类型 | E:长度 | F:备注 | G:数量 | H:总面积 | I:图号 | J:开料尺寸 | K:异形标准
COL_SEQ      = 1   # A 序号
COL_SPEC_NAME = 2  # B 规格名称（模板编号原文）
COL_WIDTH    = 3   # C 宽度
COL_TYPE     = 4   # D 类型（规格代码）
COL_LENGTH   = 5   # E 长度
COL_REMARK   = 6   # F 备注（异形标志）
COL_QTY      = 7   # G 数量
COL_AREA     = 8   # H 总面积
COL_DRAWING  = 9   # I 图号
COL_CUTTING  = 10  # J 开料尺寸
COL_SHAPE    = 11  # K 异形标准

# 表头行和数据行定义（1-indexed）
HEADER_ROWS  = 6   # 前6行是表头（默认值，实际会动态检测）
DATA_START_ROW = 7 # 数据从第7行开始（默认值，实际会动态检测）
FOOTER_TRIGGER = 45  # 当数据行超过这行时需要插入空行保护尾部
TOTAL_ROW_OFFSET = 3  # 合计行在最后一行数据后3行（可根据模板调整）

# 用于识别表头行的关键字
HEADER_KEYWORDS = ['序号', '规格名称']

# 编号/份数位置（已废弃，改为动态查找"份数"和"编号"标签右边的单元格）
# COPIES_CELL  = 'N1'   # 份数
# NUMBER_CELL  = 'N2'   # 编号




# ============================================================
# 模板编号验证函数（模块级别，供所有函数调用）
# ============================================================
# 无效模板编号的排除列表
_INVALID_TEMPLATE_VALUES = {
    '', 'nan', 'none', 'null', 'n/a', '#n/a', '#na', 
    '合计', '小计', '总计', '汇总', '平均', '最大', '最小',
    '序号', '编号', '模板编号', '规格', '名称', '数量', '面积',
    '宽度', '长度', '类型', '备注', '备注1', '备注2',
    # 直接添加常见的区域标记
    'A区', 'B区', 'C区', 'D区', 'E区', 'F区',
    'A区特殊', 'B区特殊', 'A区特殊情况', 'B区特殊情况',
}

# 无效模板编号的包含排除列表（只要包含这些字符/字符串就视为无效）
_INVALID_TEMPLATE_CONTAINS = [
    '区', '楼', '层', '户', '室', '部位', '位置', '合计', '小计',
    '脱模剂', '隔离剂', '除', '备注', '说明', '附注', '注：', '注意',
]

# 无效模板编号的前缀匹配（以这些开头的都视为无效）
_INVALID_TEMPLATE_PREFIXES = [
    'A', 'B', 'C', 'D',  # 单字母前缀，如A区、B区等
]

def _is_valid_template_no(val) -> bool:
    """
    检查模板编号是否有效
    用于过滤掉"A区"、"B区"、"除（A脱模剂）1/6-3"、"19"、"20"等无效行

    有效的模板编号必须：
    1. 包含至少一个字母（字母是规格类型的标识，如BA、W、SL、SC等）
    2. 包含数字（尺寸规格）
    3. 不包含无效字符（如"区"、"楼"、"脱模剂"等）
    """
    if val is None:
        return False
    # 标准化：去除首尾空格，多个空格合并为一个
    s = ' '.join(str(val).strip().split())
    if not s:
        return False
    # 排除已知无效值（完全匹配，大小写不敏感）
    if s.lower() in _INVALID_TEMPLATE_VALUES or s in _INVALID_TEMPLATE_VALUES:
        return False
    # 排除包含无效字符的（如"区"、"楼"、"层"、"脱模剂"、"除"等）
    for invalid in _INVALID_TEMPLATE_CONTAINS:
        if invalid in s:
            return False
    # 排除无效前缀（如"A区"、"B区"，即单字母+区）
    if len(s) >= 2:
        first_char = s[0]
        if first_char in _INVALID_TEMPLATE_PREFIXES and any('\u4e00' <= c <= '\u9fff' for c in s[1:]):
            return False
    # 排除"数字/数字-数字"格式的行（如"6/6-2"、"1/6-3"等）
    # 这种格式是备注/标记，不是模板编号
    import re
    if re.match(r'^\d+/\d+-\d+$', s):
        return False
    return True


# ============================================================
# 辅助函数
# ============================================================
def _safe_set_cell_value(ws, row: int, column: int, value) -> bool:
    """
    安全地设置单元格的值，自动处理合并单元格的问题。
    
    当单元格是合并单元格的一部分时，找到合并区域的主单元格（左上角）并写入。
    
    Args:
        ws: worksheet对象
        row: 行号（1-indexed）
        column: 列号（1-indexed）
        value: 要写入的值
    
    Returns:
        bool: 是否成功写入
    """
    cell = ws.cell(row=row, column=column)
    
    # 如果不是合并单元格，直接写入
    if not isinstance(cell, MergedCell):
        cell.value = value
        return True
    
    # 如果是合并单元格，找到合并区域的主单元格
    merged_ranges = ws.merged_cells.ranges
    for merged_range in merged_ranges:
        if row in merged_range.rows and column in merged_range.cols:
            # 找到主单元格（左上角）
            main_cell = ws.cell(row=merged_range.min_row, column=merged_range.min_col)
            main_cell.value = value
            return True
    
    return False


def _find_effective_max_col(ws) -> int:
    """
    找到模板中实际使用的最大列号，而不是 openpyxl 的 max_column（可能包含空格式列）
    """
    max_col = 0
    # 检查合并区域
    for mr in ws.merged_cells.ranges:
        if mr.max_col > max_col:
            max_col = mr.max_col

    # 检查有值的单元格
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            if cell.value is not None and cell.column > max_col:
                max_col = cell.column

    return max_col if max_col > 0 else ws.max_column


def _find_header_row(ws, max_col: int) -> int:
    """
    动态检测表头行位置。
    查找同时包含 '序号' 和 '规格名称' 的行（合并单元格排除后）。
    返回表头行号（1-indexed），找不到则返回默认值 6。
    """
    for r in range(1, ws.max_row + 1):
        row_vals = []
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            try:
                from openpyxl.cell.cell import MergedCell
                if isinstance(cell, MergedCell):
                    continue
            except Exception:
                pass
            if cell.value is not None:
                row_vals.append(str(cell.value).strip())
        # 检查是否包含所有关键字
        if all(kw in row_vals for kw in HEADER_KEYWORDS):
            return r
    return HEADER_ROWS  # 默认返回6


def _get_template_data_rows(ws, max_col: int) -> tuple:
    """
    分析模板结构，找到：
    - 表头行（动态检测，包含"序号"和"规格名称"的行）
    - 数据起始行（表头行的下一行）
    - 尾部起始行（合计行/备注行）
    返回 (header_row, data_start_row, footer_start_row, template_row_count)
    """
    max_row = ws.max_row
    
    # 动态检测表头行
    header_row = _find_header_row(ws, max_col)
    data_start = header_row + 1  # 数据从表头下一行开始
    
    footer_start = None

    # 从下往上找合计行（包含"合计"字样）
    for r in range(max_row, data_start, -1):
        for c in range(1, max_col + 1):
            cell_val = ws.cell(row=r, column=c).value
            if cell_val and '合计' in str(cell_val):
                footer_start = r
                break
        if footer_start:
            break

    if footer_start is None:
        footer_start = max_row  # 没找到就默认最后一行

    return header_row, data_start, footer_start, max_row


def _copy_row_style(ws, src_row: int, dst_row: int, max_col: int):
    """复制一行的单元格样式到另一行，跳过 MergedCell（只读）"""
    for col in range(1, max_col + 1):
        src_cell = ws.cell(row=src_row, column=col)
        dst_cell = ws.cell(row=dst_row, column=col)

        if isinstance(src_cell, MergedCell) or isinstance(dst_cell, MergedCell):
            continue

        if src_cell.has_style:
            dst_cell.font = copy.copy(src_cell.font)
            dst_cell.border = copy.copy(src_cell.border)
            dst_cell.fill = copy.copy(src_cell.fill)
            dst_cell.number_format = src_cell.number_format
            dst_cell.protection = copy.copy(src_cell.protection)
            dst_cell.alignment = copy.copy(src_cell.alignment)

    src_dim = ws.row_dimensions.get(src_row)
    if src_dim:
        ws.row_dimensions[dst_row].height = src_dim.height


def _batch_copy_data_row_styles(ws, first_new_row: int, last_new_row: int, template_row: int, max_col: int):
    """
    批量将模板数据行样式复制到 new_row_range 范围内的所有行。
    使用样式对象缓存来加速。
    """
    if first_new_row > last_new_row:
        return

    # 预缓存模板行的样式对象
    style_cache = {}
    for col in range(1, max_col + 1):
        src = ws.cell(row=template_row, column=col)
        if src.has_style:
            style_cache[col] = {
                'font': copy.copy(src.font),
                'border': copy.copy(src.border),
                'fill': copy.copy(src.fill),
                'number_format': src.number_format,
                'protection': copy.copy(src.protection),
                'alignment': copy.copy(src.alignment),
            }

    if not style_cache:
        return

    src_dim = ws.row_dimensions.get(template_row)
    row_height = src_dim.height if src_dim and src_dim.height else None

    for row in range(first_new_row, last_new_row + 1):
        for col, styles in style_cache.items():
            dst = ws.cell(row=row, column=col)
            dst.font = styles['font']
            dst.border = styles['border']
            dst.fill = styles['fill']
            dst.number_format = styles['number_format']
            dst.protection = styles['protection']
            dst.alignment = styles['alignment']
        if row_height:
            ws.row_dimensions[row].height = row_height


def _move_footer_down(ws, old_footer_start: int, shift_rows: int, max_col: int):
    """
    将 footer 区域（old_footer_start 到 ws.max_row）下移 shift_rows 行。
    不使用 insert_rows（太慢），而是直接逐格复制内容+样式到新位置。
    """
    if shift_rows <= 0:
        return

    max_src_row = ws.max_row

    # ① 先处理合并区域：解除旧合并，在新位置重建
    merge_ranges_to_recreate = []
    for merge_range in list(ws.merged_cells.ranges):
        mr_min_row = merge_range.min_row
        mr_max_row = merge_range.max_row
        if mr_min_row >= old_footer_start:
            merge_ranges_to_recreate.append((
                mr_min_row + shift_rows,
                merge_range.min_col,
                mr_max_row + shift_rows,
                merge_range.max_col,
            ))
            ws.unmerge_cells(str(merge_range))

    # ② 从下往上逐行复制 footer 内容到新位置
    for src_row in range(max_src_row, old_footer_start - 1, -1):
        dst_row = src_row + shift_rows
        for col in range(1, max_col + 1):
            src_cell = ws.cell(row=src_row, column=col)
            dst_cell = ws.cell(row=dst_row, column=col)

            if isinstance(src_cell, MergedCell):
                continue

            try:
                dst_cell.value = src_cell.value
            except AttributeError:
                pass
            if src_cell.has_style:
                try:
                    dst_cell.font = copy.copy(src_cell.font)
                    dst_cell.border = copy.copy(src_cell.border)
                    dst_cell.fill = copy.copy(src_cell.fill)
                    dst_cell.number_format = src_cell.number_format
                    dst_cell.protection = copy.copy(src_cell.protection)
                    dst_cell.alignment = copy.copy(src_cell.alignment)
                except AttributeError:
                    pass

        # 行高
        src_dim = ws.row_dimensions.get(src_row)
        if src_dim and src_dim.height:
            ws.row_dimensions[dst_row].height = src_dim.height

        # 清除旧行内容
        for col in range(1, max_col + 1):
            try:
                ws.cell(row=src_row, column=col).value = None
            except AttributeError:
                pass

    # ③ 在新位置重建合并区域
    for min_row, min_col, max_row_r, max_col_r in merge_ranges_to_recreate:
        try:
            ws.merge_cells(start_row=min_row, start_column=min_col,
                           end_row=max_row_r, end_column=max_col_r)
        except Exception:
            pass


def generate_logistics_cards(
    production_df: pd.DataFrame,
    template_path: str,
    output_dir: str,
    sheet_metadata_list: list,
    generation_count: int = 1,
) -> tuple:
    """
    生成物流卡 Excel 文件列表
    sheet_metadata_list: build_sheet_metadata() 的返回值
    返回: (生成的文件路径列表, 模板编号到物流卡信息的映射)
    数据归属映射格式: {模板编号: {'template_type': str, 'number': str}}
    """
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    if not sheet_metadata_list:
        return [], {}

    total_files = sheet_metadata_list[-1]['total_files']
    generated_files = []
    
    # 模板编号到物流卡信息的映射: {模板编号: {'template_type': str, 'number': str}}
    template_card_map = {}

    # 按文件分组
    files_dict = {}
    for meta in sheet_metadata_list:
        fi = meta['file_idx']
        if fi not in files_dict:
            files_dict[fi] = []
        files_dict[fi].append(meta)

    for file_idx, metas in sorted(files_dict.items()):
        out_path = output_dir / f"物流卡_{file_idx:02d}.xlsx"

        # 生成文件并获取模板类型信息和模板编号列表
        template_types, sheet_template_nos = _generate_single_file(
            template_path=template_path,
            output_path=str(out_path),
            sheet_metas=metas,
            file_idx=file_idx,
            total_files=total_files,
            generation_count=generation_count,
        )
        
        # 构建模板编号到物流卡信息的映射
        for meta in metas:
            sheet_key = (file_idx, meta['sheet_idx'])
            template_type = template_types.get(sheet_key, '')
            number_str = meta['number_str']
            
            # 获取该sheet中的所有模板编号
            template_nos = sheet_template_nos.get(sheet_key, [])

            print(f"[DEBUG] Sheet {sheet_key}: found {len(template_nos)} template numbers, type={_safe_str(template_type)}, number={_safe_str(number_str)}")
            for template_no in template_nos:
                if template_no:  # 只记录非空的模板编号
                    template_card_map[template_no] = {
                        'template_type': template_type,
                        'number': number_str
                    }
        
        generated_files.append(str(out_path))

    return generated_files, template_card_map


def _create_template_base(template_path: str):
    """
    加载模板，返回一个「模板基底 workbook」。
    所有 sheet 都从这一个 workbook 中 copy_worksheet 出来。
    """
    base_wb = load_workbook(template_path)
    return base_wb


def _prepare_footer_data(ws, footer_start: int, max_col: int):
    """
    从模板 sheet 中提取 footer 区域的原始数据（值+样式+合并区域），
    返回一个可复制的结构化数据。
    这样后续只需要在 footer 区域做偏移复制，不需要每次重新从模板读。
    """
    footer_data = {
        'rows': {},  # row -> {col -> (value, font, border, fill, ...)}
        'merges': [],
        'row_heights': {},
    }

    # 收集 footer 行数据（从 footer_start 到 max_row）
    max_row = ws.max_row
    for r in range(footer_start, max_row + 1):
        row_data = {}
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell, MergedCell):
                continue
            if cell.value is not None or cell.has_style:
                row_data[c] = {
                    'value': cell.value,
                    'font': copy.copy(cell.font) if cell.has_style else None,
                    'border': copy.copy(cell.border) if cell.has_style else None,
                    'fill': copy.copy(cell.fill) if cell.has_style else None,
                    'number_format': cell.number_format if cell.has_style else None,
                    'protection': copy.copy(cell.protection) if cell.has_style else None,
                    'alignment': copy.copy(cell.alignment) if cell.has_style else None,
                }
        if row_data:
            footer_data['rows'][r] = row_data

        dim = ws.row_dimensions.get(r)
        if dim and dim.height:
            footer_data['row_heights'][r] = dim.height

    # 收集合并区域
    for mr in ws.merged_cells.ranges:
        if mr.min_row >= footer_start:
            footer_data['merges'].append(str(mr))

    return footer_data


def _generate_single_file(
    template_path: str,
    output_path: str,
    sheet_metas: list,
    file_idx: int,
    total_files: int,
    generation_count: int,
) -> tuple:
    """生成单个 Excel 文件（含多个 sheet）
    返回: ({(file_idx, sheet_idx): template_type}, {(file_idx, sheet_idx): [template_no, ...]})
    """

    # 加载模板到一个临时工作簿
    base_wb = load_workbook(template_path)
    template_ws = base_wb.active

    # 确定有效列范围（不复制256列，只复制实际使用的列）
    max_col = _find_effective_max_col(template_ws)

    # 分析模板结构
    header_row, data_start, footer_start, template_max_row = _get_template_data_rows(template_ws, max_col)
    template_empty_row = data_start
    template_data_rows = footer_start - data_start
    
    # 从模板A4单元格提取模板类型
    template_type_cell = template_ws.cell(row=4, column=1).value
    template_type = _extract_template_type(template_type_cell)

    # 预提取模板样式缓存（为后续新行样式复制用）
    style_cache = {}
    for col in range(1, max_col + 1):
        src = template_ws.cell(row=template_empty_row, column=col)
        if src.has_style:
            style_cache[col] = {
                'font': copy.copy(src.font),
                'border': copy.copy(src.border),
                'fill': copy.copy(src.fill),
                'number_format': src.number_format,
                'protection': copy.copy(src.protection),
                'alignment': copy.copy(src.alignment),
            }

    src_dim = template_ws.row_dimensions.get(template_empty_row)
    row_height = src_dim.height if src_dim and src_dim.height else None

    # 收集列宽
    col_widths = {}
    for col_letter, col_dim in template_ws.column_dimensions.items():
        if col_dim.width:
            col_widths[col_letter] = col_dim.width

    # 收集合并区域列表（字符串形式）
    merge_strs = [str(mr) for mr in template_ws.merged_cells.ranges]

    # 收集行高
    row_heights = {}
    for row_idx, row_dim in template_ws.row_dimensions.items():
        if row_dim.height:
            row_heights[row_idx] = row_dim.height

    # 预提取所有单元格数据（值 + 样式），避免后续多次访问
    # 存储格式：{row: {col: (value, has_style, font, border, fill, nf, prot, align)}}
    all_cells_data = {}
    for row in template_ws.iter_rows(min_row=1, max_row=template_max_row, min_col=1, max_col=max_col):
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            r, c = cell.row, cell.column
            if cell.value is not None or cell.has_style:
                entry = {'value': cell.value}
                if cell.has_style:
                    entry['font'] = cell.font
                    entry['border'] = cell.border
                    entry['fill'] = cell.fill
                    entry['number_format'] = cell.number_format
                    entry['protection'] = cell.protection
                    entry['alignment'] = cell.alignment
                all_cells_data[(r, c)] = entry

    # 创建输出工作簿
    out_wb = openpyxl.Workbook()
    for sn in out_wb.sheetnames:
        del out_wb[sn]
    
    # 记录每个sheet的模板类型和模板编号列表
    sheet_template_types = {}
    sheet_template_nos = {}

    # 为每个 sheet 创建页面
    for meta in sheet_metas:
        group_key = meta['group_key']
        sheet_df = meta['sheet_df']
        sheet_idx = meta['sheet_idx']
        number_str = meta['number_str']
        copies_str = meta['copies_str']
        
        # 记录模板类型和模板编号列表
        sheet_key = (file_idx, sheet_idx)
        sheet_template_types[sheet_key] = template_type
        # 提取该sheet中的所有模板编号（标准化：去除首尾空格，多个空格合并为一个）
        template_nos = []
        if not sheet_df.empty and '模板编号' in sheet_df.columns:
            for val in sheet_df['模板编号']:
                if val is not None:
                    # 标准化：去除首尾空格，多个空格合并为一个
                    s = ' '.join(str(val).strip().split())
                    if s and s.lower() not in ('nan', 'none', ''):
                        template_nos.append(s)
        sheet_template_nos[sheet_key] = template_nos

        # 生成 sheet 名称
        parts = group_key.rsplit('___', 1)
        category = parts[0]
        shape = parts[1] if len(parts) > 1 else '异形'
        sheet_name = _make_sheet_name(category, shape, sheet_idx, sheet_metas)

        new_ws = out_wb.create_sheet(title=sheet_name[:31])

        # ① 设置列宽
        for col_letter, width in col_widths.items():
            new_ws.column_dimensions[col_letter].width = width

        # ② 设置行高
        for row_idx, height in row_heights.items():
            new_ws.row_dimensions[row_idx].height = height

        # ③ 复制所有单元格数据和样式
        for (r, c), entry in all_cells_data.items():
            dst_cell = new_ws.cell(row=r, column=c)
            dst_cell.value = entry['value']
            if 'font' in entry:
                dst_cell.font = copy.copy(entry['font'])
                dst_cell.border = copy.copy(entry['border'])
                dst_cell.fill = copy.copy(entry['fill'])
                dst_cell.number_format = entry['number_format']
                dst_cell.protection = copy.copy(entry['protection'])
                dst_cell.alignment = copy.copy(entry['alignment'])

        # ④ 复制合并区域
        for ms in merge_strs:
            new_ws.merge_cells(ms)

        # ⑤ 如果数据超出模板预留行，下移 footer
        data_rows_needed = len(sheet_df) if not sheet_df.empty else 0
        current_footer_row = footer_start

        if data_rows_needed > template_data_rows:
            extra_rows = data_rows_needed - template_data_rows
            _move_footer_down(new_ws, footer_start, extra_rows, max_col)
            current_footer_row = footer_start + extra_rows

        # ⑥ 填充数据
        _fill_data(new_ws, sheet_df, data_start, current_footer_row)

        # ⑦ 批量复制样式（只为超出模板原始数据行的新行复制）
        if style_cache and data_rows_needed > template_data_rows:
            first_new_row = footer_start
            last_new_row = current_footer_row - 1
            for row in range(first_new_row, last_new_row + 1):
                for col, styles in style_cache.items():
                    dst = new_ws.cell(row=row, column=col)
                    dst.font = copy.copy(styles['font'])
                    dst.border = copy.copy(styles['border'])
                    dst.fill = copy.copy(styles['fill'])
                    dst.number_format = styles['number_format']
                    dst.protection = copy.copy(styles['protection'])
                    dst.alignment = styles['alignment']
                if row_height:
                    new_ws.row_dimensions[row].height = row_height

        # ⑧ 填充编号和份数
        _fill_header_meta(new_ws, number_str, copies_str, header_row)

        # ⑨ 更新合计行公式
        _update_total_row(new_ws, current_footer_row, data_start)

    out_wb.save(output_path)
    base_wb.close()
    
    return sheet_template_types, sheet_template_nos


def _make_sheet_name(category: str, shape: str, sheet_idx: int, all_metas: list) -> str:
    """生成 sheet 名称（category 此时是 sub_category，如 p_board_gy_db）"""
    cat_map = {
        'p_board': 'P板',
        'p_board_kawa': 'P板(KA＆WA)',
        'p_board_gy_db': 'P板(GY＆DB)',
        'p_board_tb': 'P板(TBEC＆TBYC)',
        'yinjiao': '阴角',
        'yinjiao_sp_spe': '阴角(SP＆SPE)',
        'yacao': '压槽',
        'yiti': '一体型材',
        'ec': 'EC',
        'r_angle': 'R角',
        'accessories': '配件',
        'airplane': '飞机板',
        # 通用新分组
        'xc_yc': '含XC/YC',
        'drawing_a': '含图号A',
    }

    # 中括号分组：category 格式为 "..._bracket_<中文内容>"
    # 动态提取括号内容作为显示名
    if '_bracket_' in category:
        bracket_part = category.split('_bracket_', 1)[1]
        cat_name = f'[{bracket_part}]'
    else:
        cat_name = cat_map.get(category, category)
    shape_name = shape

    base_name = f"{cat_name}-{shape_name}"
    # Excel sheet 名称不允许包含 / \ ? * [ ] : 等字符，替换为全角或安全字符
    base_name = base_name.replace('/', '＆').replace('\\', '-').replace('?', '').replace('*', '').replace('[', '(').replace(']', ')')

    # group_key 格式: '<sub_category>___<shape>'
    target_gk = f"{category}___{shape}"
    same_group = [m for m in all_metas if m['group_key'] == target_gk]
    if len(same_group) > 1:
        current_pos = None
        for i, m in enumerate(same_group):
            if m['sheet_idx'] == sheet_idx:
                current_pos = i + 1
                break
        if current_pos:
            base_name = f"{cat_name}-{shape_name}({current_pos})"

    return base_name[:31]


def _fill_data(ws, df: pd.DataFrame, data_start: int, footer_row: int):
    """将 DataFrame 的数据填充到 worksheet"""
    if df.empty:
        return

    for row_offset, (_, row_data) in enumerate(df.iterrows()):
        row_num = data_start + row_offset
        if row_num >= footer_row:
            break

        seq = row_offset + 1

        _safe_set_cell_value(ws, row_num, COL_SEQ, seq)
        _safe_set_cell_value(ws, row_num, COL_SPEC_NAME, str(row_data.get('模板编号', '')))

        width_val = row_data.get('宽度', '')
        if str(width_val).strip() not in ('', 'nan', 'None'):
            try:
                _safe_set_cell_value(ws, row_num, COL_WIDTH, int(float(width_val)))
            except (ValueError, TypeError):
                _safe_set_cell_value(ws, row_num, COL_WIDTH, width_val)

        _safe_set_cell_value(ws, row_num, COL_TYPE, str(row_data.get('规格', '')))

        length_val = row_data.get('长度', '')
        if str(length_val).strip() not in ('', 'nan', 'None'):
            try:
                _safe_set_cell_value(ws, row_num, COL_LENGTH, int(float(length_val)))
            except (ValueError, TypeError):
                _safe_set_cell_value(ws, row_num, COL_LENGTH, length_val)

        _safe_set_cell_value(ws, row_num, COL_REMARK, str(row_data.get('异形标志', '')))

        qty_val = row_data.get('数量', '')
        if str(qty_val).strip() not in ('', 'nan', 'None'):
            try:
                _safe_set_cell_value(ws, row_num, COL_QTY, int(float(qty_val)))
            except (ValueError, TypeError):
                _safe_set_cell_value(ws, row_num, COL_QTY, qty_val)

        area_val = row_data.get('面积', '')
        if str(area_val).strip() not in ('', 'nan', 'None'):
            try:
                area_float = float(area_val)
                # 面积为0时不填充，保持单元格为空
                if area_float != 0:
                    _safe_set_cell_value(ws, row_num, COL_AREA, round(area_float, 4))
            except (ValueError, TypeError):
                _safe_set_cell_value(ws, row_num, COL_AREA, area_val)

        _safe_set_cell_value(ws, row_num, COL_DRAWING, str(row_data.get('加工图号', '')))
        _safe_set_cell_value(ws, row_num, COL_CUTTING, str(row_data.get('_cutting', '')))
        _safe_set_cell_value(ws, row_num, COL_SHAPE, str(row_data.get('_shape', '')))


def _fill_header_meta(ws, number_str: str, copies_str: str, header_end_row: int = 10):
    """填充编号和份数
    
    动态查找包含"份数"的单元格，将copies_str填入其右边的单元格；
    动态查找包含"编号"的单元格，将number_str填入其右边的单元格。
    """
    copies_filled = False
    number_filled = False

    for row in ws.iter_rows(min_row=1, max_row=header_end_row):
        for cell in row:
            val = str(cell.value).strip() if cell.value else ''

            # 匹配"份数"标签（如"′份数"、"份数"等）
            if not copies_filled and '份数' in val:
                # 找到右边的单元格
                right_col = cell.column + 1
                right_cell = ws.cell(row=cell.row, column=right_col)
                # 如果右边是合并单元格，找主单元格
                try:
                    right_cell.value = copies_str
                    copies_filled = True
                except AttributeError:
                    pass

            # 匹配"编号"标签（如"′编号"、"编号"等），但排除含"规格编号"、"型材编号"等干扰词
            if not number_filled and '编号' in val and '规格' not in val and '型材' not in val and '图' not in val and '序' not in val:
                # 找到右边的单元格
                right_col = cell.column + 1
                right_cell = ws.cell(row=cell.row, column=right_col)
                try:
                    right_cell.value = number_str
                    number_filled = True
                except AttributeError:
                    pass

    # 兼容旧逻辑：若没有找到动态位置，仍扫描含"共X份"的单元格并更新
    if not copies_filled or not number_filled:
        for row in ws.iter_rows(min_row=1, max_row=header_end_row):
            for cell in row:
                val = str(cell.value) if cell.value else ''
                if not copies_filled and '共' in val and '份' in val:
                    try:
                        cell.value = copies_str
                        copies_filled = True
                    except AttributeError:
                        pass
                if not number_filled and re.match(r'^\d+/\d+-\d+$', val.strip()):
                    try:
                        cell.value = number_str
                        number_filled = True
                    except AttributeError:
                        pass


def _extract_template_type(cell_value) -> str:
    """
    从A4单元格内容中提取模板类型
    格式: "模板类型：XXX" -> 返回 "XXX"
    """
    if not cell_value:
        return ''
    val = str(cell_value).strip()
    # 匹配 "模板类型：" 或 "模板类型:" 后面的内容
    match = re.search(r'模板类型[：:]\s*(.+)', val)
    if match:
        return match.group(1).strip()
    return val


def _update_total_row(ws, footer_row: int, data_start: int):
    """更新合计行的汇总公式"""
    last_data_row = footer_row - 1
    if last_data_row < data_start:
        last_data_row = data_start

    # 计算数量列和面积列的列字母
    qty_col_letter = get_column_letter(COL_QTY)
    area_col_letter = get_column_letter(COL_AREA)

    for row in range(footer_row, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            val = str(cell.value) if cell.value else ''
            if '合计' in val or 'SUM' in str(val).upper():
                # 更新数量列的求和公式（合计单元格右边第1列）
                qty_cell_addr = f"{qty_col_letter}{row}"
                qty_cell = ws[qty_cell_addr]
                if not isinstance(qty_cell, MergedCell):
                    qty_cell.value = f"=SUM({qty_col_letter}{data_start}:{qty_col_letter}{last_data_row})"
                
                # 更新面积列的求和公式（合计单元格右边第2列）
                area_cell_addr = f"{area_col_letter}{row}"
                area_cell = ws[area_cell_addr]
                if not isinstance(area_cell, MergedCell):
                    area_cell.value = f"=SUM({area_col_letter}{data_start}:{area_col_letter}{last_data_row})"
                break


# ============================================================
# 主入口函数
# ============================================================

def run_generation(
    production_file: str,
    template_file: str,
    output_dir: str,
    generation_count: int = 1,
) -> tuple:
    """
    完整生成流程入口
    返回: (生成的文件路径列表, 日志信息)
    """
    from .data_processor import (
        read_production_order, process_data,
        sort_and_split_groups, build_sheet_metadata
    )

    logs = []

    # Step0: 检测是否为香港项目（文件名含"香港"）
    is_hk_project = '香港' in Path(production_file).name
    if is_hk_project:
        logs.append("🌏 检测为香港项目，将对 WR 规格进行独立分组")

    # Step1: 读取生产单
    logs.append("📖 正在读取生产单...")
    try:
        df = read_production_order(production_file)
        logs.append(f"✅ 读取成功，共 {len(df)} 条数据")
    except Exception as e:
        logs.append(f"❌ 读取失败: {e}")
        return [], logs

    if df.empty:
        logs.append("⚠️ 生产单中没有有效数据")
        return [], logs

    # Step2: 处理数据
    logs.append("⚙️ 正在处理数据（判定大类、标准/异形）...")
    try:
        processed_df = process_data(df, is_hk_project=is_hk_project)
        shape_counts = processed_df.groupby(['_category', '_shape']).size()
        for (cat, shape), cnt in shape_counts.items():
            logs.append(f"  · {cat} / {shape}: {cnt} 条")
        # ---- 调试：写文件日志 ----
        _debug_log_hk_check(processed_df, is_hk_project, output_dir)
    except Exception as e:
        logs.append(f"❌ 数据处理失败: {e}")
        return [], logs

    # Step3: 分组排序
    logs.append("🔀 正在分组、排序、按最大包件数截断...")
    try:
        groups = sort_and_split_groups(processed_df)
        total_sheets = sum(len(v) for v in groups.values())
        logs.append(f"✅ 共生成 {total_sheets} 个 sheet 数据包")
    except Exception as e:
        # 安全处理异常信息，避免Windows编码问题
        import sys
        err_type = type(e).__name__
        # 只使用错误类型，不使用错误消息，避免编码问题
        logs.append(f"❌ 分组失败: {err_type}")
        # 打印详细错误到stderr（只使用英文）
        print(f"[ERROR] sort_and_split_groups failed: {err_type}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        return [], logs

    # Step4: 构建 sheet 元数据
    logs.append("📋 正在计算编号和份数...")
    try:
        sheet_metas = build_sheet_metadata(groups, generation_count)
        total_files = sheet_metas[-1]['total_files'] if sheet_metas else 0
        logs.append(f"✅ 将生成 {total_files} 个 Excel 文件")
    except Exception as e:
        logs.append(f"❌ 元数据计算失败: {e}")
        return [], logs

    if not sheet_metas:
        logs.append("⚠️ 没有可生成的数据")
        return [], logs

    # Step5: 生成 Excel
    logs.append("📝 正在生成物流卡 Excel...")
    try:
        output_files, template_card_map = generate_logistics_cards(
            production_df=processed_df,
            template_path=template_file,
            output_dir=output_dir,
            sheet_metadata_list=sheet_metas,
            generation_count=generation_count,
        )
        for f in output_files:
            logs.append(f"  ✅ 生成: {Path(f).name}")
    except Exception as e:
        import traceback
        logs.append(f"❌ Excel 生成失败: {e}")
        logs.append(traceback.format_exc())
        return [], logs

    logs.append(f"🎉 完成！共生成 {len(output_files)} 个文件")
    return output_files, logs


def generate_record_table(
    production_file: str,
    template_card_map: dict,
    output_dir: str,
) -> str:
    """
    生成清单记录表
    直接拷贝原始生产清单文件，在最后一列新增"记录"列
    根据"模板编号"匹配对应的物流卡信息

    Args:
        production_file: 原始生产单文件路径
        template_card_map: 模板编号到物流卡信息的映射 {模板编号: {'template_type': str, 'number': str}}
        output_dir: 输出目录

    Returns:
        生成的记录表文件路径
    """
    import shutil
    from openpyxl import load_workbook

    # 生成输出文件路径
    output_path = Path(output_dir) / "生产记录表.xlsx"
    
    # 直接拷贝原始文件
    shutil.copy2(production_file, output_path)
    
    # 使用openpyxl打开并添加"记录"列
    wb = load_workbook(output_path)
    ws = wb.active
    
    # 找到"模板编号"列和最后一列
    template_no_col = None
    header_row = None
    max_col = ws.max_column
    
    # 在前10行查找"模板编号"列（表头可能在不同位置）
    for row in range(1, 11):
        for col in range(1, max_col + 1):
            cell_value = ws.cell(row=row, column=col).value
            if cell_value and '模板编号' in str(cell_value):
                template_no_col = col
                header_row = row
                break
        if template_no_col:
            break
    
    # 添加"记录"列标题（写在表头行，确保后续步骤可以找到该列）
    record_col = max_col + 1
    title_row = header_row if header_row else 1
    _safe_set_cell_value(ws, title_row, record_col, "记录")
    
    # 确定数据起始行（从表头行下一行开始，跳过空行）
    if header_row:
        data_start_row = header_row + 1
        # 跳过可能的空行或副表头行（检查模板编号列是否为空）
        while data_start_row <= ws.max_row:
            val = ws.cell(row=data_start_row, column=template_no_col).value
            if val is not None and str(val).strip() not in ('', 'nan', 'none'):
                break
            data_start_row += 1
    else:
        # 如果没找到表头，使用默认逻辑
        data_start_row = 2
        first_cell = ws.cell(row=2, column=1).value
        if first_cell and str(first_cell).strip() in ['序号', '编号', 'NO.', 'No.']:
            data_start_row = 3

    # 调试：打印映射内容（使用安全字符串处理）
    print(f"[DEBUG] template_card_map has {len(template_card_map)} entries")
    if len(template_card_map) > 0:
        safe_items = {k: _safe_str(v) for k, v in list(template_card_map.items())[:5]}
        print(f"[DEBUG] First 5 entries: {safe_items}")

    # 填充记录数据
    for row_idx in range(data_start_row, ws.max_row + 1):
        # 获取该行的模板编号（标准化：去除首尾空格，多个空格合并为一个）
        template_no = ''
        if template_no_col:
            val = ws.cell(row=row_idx, column=template_no_col).value
            if val is not None:
                template_no = ' '.join(str(val).strip().split())
        
        # 根据模板编号查找对应的物流卡信息
        if template_no and template_no in template_card_map:
            card_info = template_card_map[template_no]
            template_type = card_info.get('template_type', '')
            number = card_info.get('number', '')
            record = f"{template_type} {number}".strip()
            _safe_set_cell_value(ws, row_idx, record_col, record)
        else:
            # 调试：记录未匹配的模板编号（使用_safe_str避免编码问题）
            if template_no:
                print(f"[DEBUG] Row {row_idx}: template '{_safe_str(template_no)}' not found in map")
            _safe_set_cell_value(ws, row_idx, record_col, '')

    # 保存并关闭
    wb.save(output_path)
    wb.close()

    return str(output_path)


def _extract_qty_area_from_logistics_cards(logistics_card_files: list) -> dict:
    """
    从物流卡文件中提取每个模板编号的数量和总面积汇总
    返回: {模板编号: {'qty': 总数量, 'area': 总面积}}

    物流卡列映射（调整后）：
    A=序号 | B=规格名称 | C=宽度 | D=类型 | E=长度 | F=备注 | G=数量 | H=总面积 | I=图号 | J=开料尺寸 | K=异形标准
    """
    from openpyxl import load_workbook

    # 模板编号汇总: {模板编号: {'qty': 总数量, 'area': 总面积}}
    template_summary = {}

    # 固定列位置（基于物流卡模板）
    COL_SPEC_NAME = 2   # B 规格名称
    COL_QTY       = 7   # G 数量
    COL_AREA      = 8   # H 总面积

    for card_file in logistics_card_files:
        try:
            wb = load_workbook(card_file, data_only=True)
            for ws in wb.worksheets:
                # 查找表头行
                header_row = None
                for row_idx in range(1, 11):
                    val = ws.cell(row=row_idx, column=COL_SPEC_NAME).value
                    if val and ('规格名称' in str(val) or '模板编号' in str(val)):
                        header_row = row_idx
                        break

                if header_row is None:
                    continue

                # 数据起始行
                data_start = header_row + 1

                # 遍历数据行 - 遍历全部数据行，不跳过
                for row_idx in range(data_start, ws.max_row + 1):
                    # 获取模板编号
                    spec_val = ws.cell(row=row_idx, column=COL_SPEC_NAME).value
                    if spec_val is None:
                        continue
                    spec_str = str(spec_val).strip()
                    if not spec_str or spec_str.lower() in ('nan', 'none', '序号', '规格名称'):
                        continue

                    # 获取数量（从G列）
                    qty = 0.0
                    qty_val = ws.cell(row=row_idx, column=COL_QTY).value
                    if qty_val is not None:
                        try:
                            qty = float(qty_val)
                        except (ValueError, TypeError):
                            pass

                    # 获取面积（从H列）
                    area = 0.0
                    area_val = ws.cell(row=row_idx, column=COL_AREA).value
                    if area_val is not None:
                        try:
                            area = float(area_val)
                        except (ValueError, TypeError):
                            pass

                    # 累加到汇总
                    if spec_str not in template_summary:
                        template_summary[spec_str] = {'qty': 0.0, 'area': 0.0}
                    template_summary[spec_str]['qty'] += qty
                    template_summary[spec_str]['area'] += area

            wb.close()
        except Exception:
            continue

    return template_summary




def generate_packing_record_table(
    packing_file: str,
    logistics_card_files: list,
    output_dir: str,
) -> str:
    """
    生成打包清单记录表

    逻辑流程（按模板编号分类处理）：
    1. 预处理清理无效行
    2. 读取所有物流卡数据到列表（含matched标记）
    3. 按打包清单的"模板编号"分类：
       a. 以类为单位处理
       b. 遍历全部物流卡数据查找匹配（跳过matched=True的行）
       c. 匹配到的行标记为matched=True
       d. 填充物流卡信息到记录列
       e. 填充数量、面积、单件面积
    4. 删除无匹配的多余数据行

    Args:
        packing_file: 原始打包清单文件路径
        logistics_card_files: 物流卡文件路径列表
        output_dir: 输出目录

    Returns:
        生成的打包清单记录表文件路径
    """
    
    import shutil
    import sys
    from openpyxl import load_workbook

    # 强制输出调试信息
    print("[DEBUG] FUNCTION generate_packing_record_table CALLED")
    print(f"[DEBUG] packing_file: {packing_file}")
    print(f"[DEBUG] logistics_card_files: {logistics_card_files}")

    # 生成输出文件路径
    output_path = Path(output_dir) / "打包清单记录表.xlsx"

    # 直接拷贝原始文件
    shutil.copy2(packing_file, output_path)

    # 使用openpyxl打开并修改
    wb = load_workbook(output_path)
    ws = wb.active

    # ============================================================
    # Step 1: 查找"模板编号"列和其他必要列
    # ============================================================
    template_no_col = None
    header_row = None
    max_col = ws.max_column

    qty_col = None
    area_col = None
    single_area_col = None

    # 调试：打印所有表头
    for row in range(1, min(4, ws.max_row + 1)):
        row_data = []
        for col in range(1, min(max_col + 1, 15)):
            cell_val = ws.cell(row=row, column=col).value
            if cell_val:
                row_data.append(f"col{col}={repr(cell_val)}")
    
    for row in range(1, 16):
        for col in range(1, max_col + 1):
            cell_value = ws.cell(row=row, column=col).value
            if cell_value:
                cell_str = str(cell_value).strip()
                if '模板编号' in cell_str and template_no_col is None:
                    template_no_col = col
                    header_row = row
                elif '数量' in cell_str and qty_col is None and '单件' not in cell_str:
                    qty_col = col
                elif '面积' in cell_str and '单件' not in cell_str and area_col is None:
                    area_col = col
                elif '单件面积' in cell_str and single_area_col is None:
                    single_area_col = col

    # ============================================================
    # Step 2: 查找或创建"记录"列、"标记"列和"单件面积"列
    # ============================================================
    install_drawing_col = None
    for col in range(1, max_col + 1):
        header_val = ws.cell(row=header_row or 1, column=col).value
        if header_val:
            header_str = str(header_val).strip()
            if '安装图号' in header_str:
                install_drawing_col = col
                break

    if install_drawing_col:
        record_col = install_drawing_col + 1
    else:
        record_col = max_col + 2
    _safe_set_cell_value(ws, header_row, record_col, "记录")

    # 创建明确的"标记"列，用于标记已填充的行
    mark_col = record_col + 1
    _safe_set_cell_value(ws, header_row, mark_col, "标记")

    # 兼容处理：如果未找到"总面积"列，自动追加一列
    if area_col is None:
        area_col = mark_col + 2
        _safe_set_cell_value(ws, header_row, area_col, "总面积")

    if single_area_col is None:
        single_area_col = mark_col + 1
        _safe_set_cell_value(ws, header_row, single_area_col, "单件面积")


    # ============================================================
    # Step 4: 确定数据起始行
    # ============================================================
    if header_row:
        data_start_row = header_row + 1
        while data_start_row <= ws.max_row:
            val = ws.cell(row=data_start_row, column=template_no_col).value
            if val:  # 只要模板编号非空即视为有效数据行
                break
            data_start_row += 1
    else:
        data_start_row = 2

    # ============================================================
    # Step 6: 读取所有物流卡数据到列表（含matched标记）
    # ============================================================
    
    # 物流卡数据列表，每个元素包含所有需要的信息和matched标记
    # 格式: [{
    #     'file_path': str, 'sheet_idx': int, 'row_idx': int,
    #     'template_type': str, 'number': str, 
    #     'qty': int, 'area': float,
    #     'matched': bool
    # }, ...]
    logistics_card_rows = []

    for file_path in logistics_card_files:
        try:
            wb_card = load_workbook(file_path, data_only=True)
            for sheet_idx, sheet in enumerate(wb_card.worksheets):
                # 获取模板类型（从A4单元格）
                template_type = ''
                a4_value = sheet.cell(row=4, column=1).value
                if a4_value:
                    template_type = _extract_template_type(a4_value)

                # 获取编号
                number = ''
                for r in sheet.iter_rows(min_row=1, max_row=10):
                    for c in r:
                        val = str(c.value).strip() if c.value else ''
                        if ('编号' in val
                                and '规格' not in val
                                and '型材' not in val
                                and '图' not in val
                                and '序' not in val):
                            right_cell = sheet.cell(row=c.row, column=c.column + 1)
                            if right_cell.value is not None:
                                candidate = str(right_cell.value).strip()
                                if candidate and candidate.lower() not in ('none', 'nan', ''):
                                    number = candidate
                                    break
                    if number:
                        break
                if not number:
                    number = str(sheet['M2'].value) if sheet['M2'].value else ''

                # 查找规格名称列
                header_row_card = None
                spec_name_col = None
                for row in range(1, 15):
                    for col in range(1, 15):
                        cell_value = sheet.cell(row=row, column=col).value
                        if cell_value and ('规格名称' in str(cell_value) or '模板编号' in str(cell_value)):
                            header_row_card = row
                            spec_name_col = col
                            break
                    if header_row_card:
                        break

                if not header_row_card or not spec_name_col:
                    continue

                # 遍历数据行，收集所有有效行
                data_start = header_row_card + 1
                for row_in_card in range(data_start, sheet.max_row + 1):
                    val = sheet.cell(row=row_in_card, column=spec_name_col).value
                    if val:  # 只要规格名称非空即视为有效
                        # 原始值
                        card_template_no_original = str(val).strip()
                        
                        # 去除所有空格：B值（前后、中间、全角空格等）
                        def normalize_template(s):
                            """去除模板编号所有空格：前后、中间、全角转半角"""
                            if not s:
                                return ''
                            # 全角转半角
                            result = []
                            for char in s:
                                code = ord(char)
                                # 全角空格 (0x3000) -> 半角空格 (0x0020)
                                if code == 0x3000:
                                    result.append(' ')
                                # 其他全角字符 (0xFF01-0xFF5E) -> 半角字符 (0x21-0x7E)
                                elif 0xFF01 <= code <= 0xFF5E:
                                    result.append(chr(code - 0xFEE0))
                                else:
                                    result.append(char)
                            # 移除所有空格
                            return ''.join(result).replace(' ', '').replace('\t', '').replace('\n', '').replace('\r', '')
                        
                        card_template_no = normalize_template(card_template_no_original)

                        # 提取数量（从物流卡的G列）
                        qty_val = sheet.cell(row=row_in_card, column=COL_QTY).value
                        qty = 1
                        if qty_val is not None:
                            try:
                                qty = int(float(qty_val))
                            except (ValueError, TypeError):
                                qty = 1

                        # 提取总面积（从物流卡的H列）
                        area_val = sheet.cell(row=row_in_card, column=COL_AREA).value
                        area = 0.0
                        if area_val is not None:
                            try:
                                area = float(area_val)
                            except (ValueError, TypeError):
                                area = 0.0

                        # 动态读取物流卡各字段（相对于规格名称列的偏移）
                        def _read_card_cell(col_offset, default=None):
                            v = sheet.cell(row=row_in_card, column=spec_name_col + col_offset).value
                            return v if v is not None else default
                        card_width  = _read_card_cell(COL_WIDTH  - COL_SPEC_NAME, '')
                        card_type   = _read_card_cell(COL_TYPE   - COL_SPEC_NAME, '')
                        card_length = _read_card_cell(COL_LENGTH - COL_SPEC_NAME, '')
                        card_remark = _read_card_cell(COL_REMARK - COL_SPEC_NAME, '')
                        card_drawing = _read_card_cell(COL_DRAWING - COL_SPEC_NAME if 'COL_DRAWING' in dir() else 8 - COL_SPEC_NAME, '')

                        logistics_card_rows.append({
                            'file_path': file_path,
                            'sheet_idx': sheet_idx,
                            'row_idx': row_in_card,
                            'logistics_card_id': f"{Path(file_path).stem}_Sheet{sheet_idx}_Row{row_in_card}",
                            'card_template_no': card_template_no,  # 物流卡的模板编号（去除所有空格后）
                            'card_template_no_original': card_template_no_original,  # 原始值
                            'template_type': template_type,
                            'number': number,
                            'qty': qty,
                            'area': area,
                            'spec_width':  card_width,
                            'spec_type':   card_type,
                            'spec_length': card_length,
                            'spec_remark': card_remark,
                            'matched': False,
                            'matched_packing_row': None,
                        })

            wb_card.close()
        except Exception as e:
            err_str = str(e).encode('utf-8', errors='replace').decode('utf-8', errors='replace')
            print(f"[WARN] Failed to read logistics card {file_path}: {err_str}")
            continue

    print(f"[DEBUG] Step 6: Read {len(logistics_card_rows)} logistics card rows")
    
    # 调试：检查 logistics_card_rows 是否包含 'BB锁条'
    bb_found_in_card = False
    for item in logistics_card_rows:
        t = item.get('card_template_no', '')
        if 'BB' in t or '锁' in t:
            print(f"[DEBUG] Found in logistics_card: {repr(t)}")
            bb_found_in_card = True
    if not bb_found_in_card:
        print(f"[DEBUG] WARNING: No 'BB' or '锁' found in logistics_card_rows!")
        print(f"[DEBUG] First 10 items: {[item.get('card_template_no', '') for item in logistics_card_rows[:10]]}")

    # ============================================================
    # Step 7: 按打包清单逐行匹配物流卡数据
    # 规则：打包清单模板编号去除所有空格 → A
    #       物流卡模板编号去除所有空格 → B
    #       A 和 B 进行精准匹配
    # ============================================================
    
    # 辅助函数：去除模板编号所有空格
    def normalize_template(s):
        """去除模板编号所有空格：前后、中间、全角转半角"""
        if not s:
            return ''
        # 全角转半角
        result = []
        for char in s:
            code = ord(char)
            # 全角空格 (0x3000) -> 半角空格 (0x0020)
            if code == 0x3000:
                result.append(' ')
            # 其他全角字符 (0xFF01-0xFF5E) -> 半角字符 (0x21-0x7E)
            elif 0xFF01 <= code <= 0xFF5E:
                result.append(chr(code - 0xFEE0))
            else:
                result.append(char)
        # 移除所有空格
        return ''.join(result).replace(' ', '').replace('\t', '').replace('\n', '').replace('\r', '')
    
    def has_chinese(s):
        """检测字符串是否包含中文"""
        if not s:
            return False
        for char in s:
            if '\u4e00' <= char <= '\u9fff':  # 中文Unicode范围
                return True
        return False
    
    def split_chinese_alpha(s):
        """切割模板编号为中文部分和字母数字部分
        返回: (chinese_part, alpha_part)
        例如: "BB锁条" -> ("锁条", "BB")
              "200D800" -> ("", "200D800")
              "GYDB" -> ("", "GYDB")
        """
        chinese_part = ''
        alpha_part = ''
        for char in s:
            if '\u4e00' <= char <= '\u9fff':
                chinese_part += char
            else:
                alpha_part += char
        return chinese_part, alpha_part
    
    def get_template_key(s):
        """获取模板编号的匹配键值
        如果包含中文和字母数字混合，切割后组合
        否则返回原值
        """
        if not s:
            return ''
        chinese_part, alpha_part = split_chinese_alpha(s)
        if chinese_part and alpha_part:
            # 混合类型：组合两部分
            return f"{alpha_part}|{chinese_part}"
        return s

    # 7.1: 收集所有有效的打包清单行及其模板编号（去除所有空格）
    packing_rows_info = []  # [(row_idx, template_no_a), ...]
    
    # 调试：打印关键参数
    print(f"[DEBUG] data_start_row={data_start_row}, template_no_col={template_no_col}, max_row={ws.max_row}")
    
    for row_idx in range(data_start_row, ws.max_row + 1):
        val = ws.cell(row=row_idx, column=template_no_col).value
        if val:
            # 去除所有空格：A值
            template_no_a = normalize_template(str(val))
            if template_no_a:  # 只要模板编号非空即视为有效
                packing_rows_info.append((row_idx, template_no_a, ''))  # 第三个参数保留兼容性
    
    print(f"[DEBUG] packing_rows_info count: {len(packing_rows_info)}")

    # ============================================================
    # Step 7.2: 按物流卡逐行匹配打包清单数据（新逻辑）
    # 规则：
    # 1. 遍历每一条物流卡数据
    # 2. 通过模板编号在打包清单中查找可匹配且未匹配的行
    # 3. 如果找不到可匹配的行，需要拷贝打包清单中该模板编号的一行
    # 4. 填充数据
    # 5. 标记该行已匹配
    # ============================================================
    
    # 动态检测记录列和标记列位置（确保填充和删除使用同一列）
    detected_record_col = None
    detected_mark_col = None
    for col in range(1, ws.max_column + 1):
        header_val = ws.cell(row=header_row, column=col).value
        if header_val:
            header_str = str(header_val)
            if '记录' in header_str and detected_record_col is None:
                detected_record_col = col
            if '标记' in header_str and detected_mark_col is None:
                detected_mark_col = col
    # 如果没找到，使用默认的列
    if detected_record_col is None:
        detected_record_col = record_col
    if detected_mark_col is None:
        detected_mark_col = mark_col
    print(f"[DEBUG] Using record column: {detected_record_col}, mark column: {detected_mark_col}")

    total_matched = 0
    total_copied_rows = 0  # 记录拷贝的行数

    # 辅助函数：判断两个模板编号是否匹配
    def templates_match(template_a, template_b):
        """判断两个模板编号是否匹配
        规则：切割后，中文部分和字母数字部分都要匹配
        """
        chinese_a, alpha_a = split_chinese_alpha(template_a)
        chinese_b, alpha_b = split_chinese_alpha(template_b)
        
        # 如果两边都是纯中文或纯字母数字，直接比较
        if not (chinese_a and alpha_a) and not (chinese_b and alpha_b):
            return template_a == template_b
        
        # 混合类型：检查两部分是否都匹配
        # 中文部分：两边都有中文时需要相等
        chinese_match = (chinese_a == chinese_b) or (not chinese_a) or (not chinese_b)
        # 字母数字部分：两边都有字母数字时需要相等
        alpha_match = (alpha_a == alpha_b) or (not alpha_a) or (not alpha_b)
        
        return chinese_match and alpha_match

    # 辅助函数：拷贝Excel行（复制整行内容和格式）
    def copy_excel_row(ws, source_row, target_row):
        """拷贝Excel行，包括单元格值和基本格式"""
        for col in range(1, ws.max_column + 1):
            source_cell = ws.cell(row=source_row, column=col)
            target_cell = ws.cell(row=target_row, column=col)
            
            # 复制值
            target_cell.value = source_cell.value
            
            # 复制字体
            if source_cell.font:
                from openpyxl.styles import Font
                target_cell.font = Font(
                    name=source_cell.font.name,
                    size=source_cell.font.size,
                    bold=source_cell.font.bold,
                    italic=source_cell.font.italic,
                    color=source_cell.font.color
                )
            
            # 复制填充
            if source_cell.fill:
                from openpyxl.styles import PatternFill
                target_cell.fill = PatternFill(
                    fill_type=source_cell.fill.fill_type,
                    fgColor=source_cell.fill.fgColor,
                    bgColor=source_cell.fill.bgColor
                )
            
            # 复制对齐
            if source_cell.alignment:
                from openpyxl.styles import Alignment
                target_cell.alignment = Alignment(
                    horizontal=source_cell.alignment.horizontal,
                    vertical=source_cell.alignment.vertical,
                    wrap_text=source_cell.alignment.wrap_text
                )
            
            # 复制边框
            if source_cell.border:
                from openpyxl.styles import Border, Side
                target_cell.border = Border(
                    left=source_cell.border.left,
                    right=source_cell.border.right,
                    top=source_cell.border.top,
                    bottom=source_cell.border.bottom
                )
        
        # 复制行高
        if source_row in ws.row_dimensions:
            ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height

    # 打印调试信息
    print(f"[DEBUG] ===== NEW MATCHING LOGIC: BY LOGISTICS CARD =====")
    print(f"[DEBUG] Total logistics card rows: {len(logistics_card_rows)}")
    print(f"[DEBUG] Total packing list rows: {len(packing_rows_info)}")

    # 用于追踪每个模板编号已经使用的行
    # 格式: {template_no: [used_row_idx_list]}
    template_used_rows = {}

    # 遍历每一条物流卡数据
    # 每处理200条打印一次进度
    _PRINT_INTERVAL = 200
    for card_idx, card_item in enumerate(logistics_card_rows):
        card_template_no = card_item.get('card_template_no', '')
        card_template_no_original = card_item.get('card_template_no_original', card_template_no)
        
        if not card_template_no:
            continue
        
        # 打印进度（每200条打印一次，使用 stderr 确保可见）
        if card_idx % _PRINT_INTERVAL == 0:
            sys.stderr.write(f"[PROGRESS] 处理物流卡行 {card_idx + 1}/{len(logistics_card_rows)}, "
                             f"已匹配 {total_matched} 条, 已拷贝 {total_copied_rows} 行\n")
            sys.stderr.flush()
        
        # 初始化该模板的已使用行列表
        if card_template_no not in template_used_rows:
            template_used_rows[card_template_no] = []
        
        # 在打包清单中查找可匹配且未使用的行
        matched_row_info = None
        
        for idx, (row_idx, template_no_a, _) in enumerate(packing_rows_info):
            # 跳过已被该模板编号使用的行
            if row_idx in template_used_rows[card_template_no]:
                continue
            
            # 尝试匹配
            if template_no_a == card_template_no or templates_match(template_no_a, card_template_no):
                matched_row_info = (idx, row_idx)
                break
        
        # 如果找不到可匹配的行，需要拷贝一行
        if matched_row_info is None:
            # 查找打包清单中该模板编号的第一行作为模板
            template_source_row = None
            for idx, (row_idx, template_no_a, _) in enumerate(packing_rows_info):
                if template_no_a == card_template_no or templates_match(template_no_a, card_template_no):
                    template_source_row = row_idx
                    break
            
            if template_source_row:
                # 找到模板行，在其后面插入新行
                # 插入位置：模板行的下一个位置
                insert_position = template_source_row + 1
                
                # 调整插入位置：如果已有同模板的拷贝行，需要插入到它们之后
                used_rows_for_template = template_used_rows[card_template_no]
                for used_row in used_rows_for_template:
                    if used_row >= insert_position:
                        insert_position = used_row + 1
                
                # 插入新行到Excel
                ws.insert_rows(insert_position)
                
                # ⚠️ 关键修复：insert_rows 后，源行数据已下移 1 位
                # 必须从新位置读取，否则 copy_excel_row 会复制空白行
                actual_source_row = template_source_row + 1
                
                # 拷贝模板行的内容到新行
                copy_excel_row(ws, actual_source_row, insert_position)
                
                # ── 修复：insert_rows 后，强制以 card_item 数据覆盖所有关键列 ─────────
                # copy_excel_row 从源行复制内容，但同一模板的第二条记录（比如 seq=136 的
                # 第二条）需要用自己物流卡的 qty/area 等数据，而非源行的数据。
                # 因此：不论源行是否有值，一律强制写入 card_item 的值。
                _src_tmpl_col     = src_col_template_no
                _src_install_col  = src_col_install_no
                _src_qty_col      = src_col_qty
                _src_area_col     = src_col_area
                _src_single_area_col = src_col_single_area
                _src_type_col     = src_col_type
                _src_width_col    = src_col_width
                _src_len_col      = src_col_length
                _src_remark_col   = src_col_remark

                card_qty  = card_item.get('qty', 0)
                card_area = card_item.get('area', 0)

                # 模板编号 → 强制覆盖
                if _src_tmpl_col:
                    ws.cell(row=insert_position, column=_src_tmpl_col).value = card_template_no

                # 安装编号 → 强制覆盖（fallback 到物流卡的 install_no）
                if _src_install_col:
                    install_val = card_item.get('install_no', '')
                    ws.cell(row=insert_position, column=_src_install_col).value = install_val

                # 数量 → 强制覆盖为当前物流卡的数量
                if _src_qty_col:
                    ws.cell(row=insert_position, column=_src_qty_col).value = card_qty

                # 总面积 → 强制覆盖
                if _src_area_col:
                    ws.cell(row=insert_position, column=_src_area_col).value = round(card_area, 4)

                # 单件面积 → 强制覆盖
                if _src_single_area_col:
                    if card_qty and card_qty > 0:
                        ws.cell(row=insert_position, column=_src_single_area_col).value = round(card_area / card_qty, 4)

                # 宽度 → 强制覆盖（从物流卡规格字段）
                if _src_width_col:
                    w = card_item.get('spec_width', '')
                    if w:
                        try:
                            ws.cell(row=insert_position, column=_src_width_col).value = int(float(str(w)))
                        except (ValueError, TypeError):
                            ws.cell(row=insert_position, column=_src_width_col).value = str(w)

                # 类型 → 强制覆盖
                if _src_type_col:
                    t = card_item.get('spec_type', '')
                    if t:
                        ws.cell(row=insert_position, column=_src_type_col).value = str(t)

                # 长度 → 强制覆盖
                if _src_len_col:
                    l = card_item.get('spec_length', '')
                    if l:
                        try:
                            ws.cell(row=insert_position, column=_src_len_col).value = int(float(str(l)))
                        except (ValueError, TypeError):
                            ws.cell(row=insert_position, column=_src_len_col).value = str(l)

                # 备注 → 强制覆盖
                if _src_remark_col:
                    r = card_item.get('spec_remark', '')
                    if r:
                        ws.cell(row=insert_position, column=_src_remark_col).value = str(r)
                
                # 更新packing_rows_info：后续所有行号+1
                for i in range(len(packing_rows_info)):
                    old_row_idx = packing_rows_info[i][0]
                    if old_row_idx >= insert_position:
                        packing_rows_info[i] = (old_row_idx + 1, packing_rows_info[i][1], packing_rows_info[i][2])
                
                # 更新已使用的行位置（因为插入了新行）
                template_used_rows[card_template_no] = [
                    row + 1 if row >= insert_position else row
                    for row in template_used_rows[card_template_no]
                ]
                
                # 添加新行到packing_rows_info并按row_idx排序
                packing_rows_info.append((insert_position, card_template_no, ''))
                packing_rows_info.sort(key=lambda x: x[0])
                
                # 标记新插入的行为已使用
                template_used_rows[card_template_no].append(insert_position)
                
                total_copied_rows += 1
                
                if total_copied_rows <= 10:  # 只打印前10次拷贝
                    print(f"[DEBUG] Copied row for template '{card_template_no}' "
                          f"(ID: {card_item.get('logistics_card_id', 'unknown')}, "
                          f"copy #{total_copied_rows}, new row: {insert_position})")
                
                matched_row_info = (insert_position, insert_position)
            else:
                # 打包清单中根本没有这个模板编号的模板行
                # 这是一个严重问题，需要报错
                err_msg = (
                    f"[ERROR] 模板编号 '{card_template_no_original}' "
                    f"(ID: {card_item.get('logistics_card_id', 'unknown')}) "
                    f"在打包清单记录表中找不到对应的模板行！"
                )
                print(err_msg)
                raise ValueError(err_msg)
        
        # 标记该行已被使用
        matched_packing_row = matched_row_info[1]
        template_used_rows[card_template_no].append(matched_packing_row)
        
        # 填充记录列（模板类型 + 编号），过滤掉0值和空值
        template_type = card_item.get('template_type', '') or ''
        number = card_item.get('number', '') or ''
        # 如果值为 '0' 或 0，转为空字符串
        if template_type in ('0', 0):
            template_type = ''
        if number in ('0', 0):
            number = ''
        # 组合并去除多余的空格
        parts = [p for p in [template_type, number] if p]
        record_value = ' '.join(parts) if parts else ''
        _safe_set_cell_value(ws, matched_packing_row, detected_record_col, record_value)
        
        # 在标记列写入标记，表示该行已被填充
        _safe_set_cell_value(ws, matched_packing_row, detected_mark_col, "✓")
        
        # 填充数量
        _safe_set_cell_value(ws, matched_packing_row, qty_col, card_item['qty'])
        
        # 填充总面积
        _safe_set_cell_value(ws, matched_packing_row, area_col, round(card_item['area'], 4))
        
        # 计算并填充单件面积
        card_qty = card_item['qty']
        card_area = card_item['area']
        if card_qty and card_qty > 0:
            single_area = card_area / card_qty
            _safe_set_cell_value(ws, matched_packing_row, single_area_col, round(single_area, 4))
        
        total_matched += 1

    print(f"[DEBUG] Matching completed: {total_matched} rows matched, {total_copied_rows} rows copied")

    # ============================================================
    # Step 8: 删除打包清单中没有数据填充的行（通过标记列判断）
    # ============================================================
    
    # 动态检测标记列位置（确保填充和删除使用同一列）
    delete_mark_col = None
    for col in range(1, ws.max_column + 1):
        header_val = ws.cell(row=header_row, column=col).value
        if header_val and '标记' in str(header_val):
            delete_mark_col = col
            break
    if delete_mark_col is None:
        delete_mark_col = detected_mark_col if 'detected_mark_col' in dir() else mark_col
    
    print(f"[DEBUG] Delete using mark column: {delete_mark_col}")
    
    # 收集所有已填充的行（从template_used_rows中提取所有被使用的行）
    filled_rows = set()
    for template_rows in template_used_rows.values():
        filled_rows.update(template_rows)
    
    # 打印调试信息
    print(f"[DEBUG] Filled rows count: {len(filled_rows)}")
    
    # 从后往前删除行（避免行号变化影响）
    # 检查标记列是否有值（有"✓"标记表示已填充）
    rows_to_delete_final = []
    for row_idx in range(data_start_row, ws.max_row + 1):
        val = ws.cell(row=row_idx, column=template_no_col).value
        if val:
            # 检查标记列是否有值（有"✓"表示已被填充）
            mark_val = ws.cell(row=row_idx, column=delete_mark_col).value
            if not mark_val:  # 标记列为空说明没有被填充
                rows_to_delete_final.append(row_idx)
    
    # 按行号降序删除
    for row_idx in sorted(rows_to_delete_final, reverse=True):
        ws.delete_rows(row_idx)
    
    print(f"[DEBUG] Deleted {len(rows_to_delete_final)} unfilled rows")

    # 保存并关闭
    wb.save(output_path)
    wb.close()

    return str(output_path)


def generate_import_label_table(
    packing_record_file: str,
    output_dir: str,
) -> tuple:
    """
    生成导入标签系统数据表
    
    Args:
        packing_record_file: 打包清单记录表文件路径
        output_dir: 输出目录
    
    Returns:
        (输出文件路径, 统计信息dict)
    """
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    import re

    # 辅助函数：计算简单的 Excel 公式
    def _eval_excel_formula(formula, row_idx, ws):
        """计算简单的 Excel 公式，支持基本运算和单元格引用"""
        if not formula or not isinstance(formula, str):
            return None
        
        # 移除开头的等号
        expr = formula[1:] if formula.startswith('=') else formula
        
        # 替换单元格引用为实际值
        # 匹配如 H11, I11 等单元格引用
        def replace_cell_ref(match):
            cell_ref = match.group(0)
            # 解析列字母和行号
            col_letters = ''.join(c for c in cell_ref if c.isalpha())
            row_num = ''.join(c for c in cell_ref if c.isdigit())
            
            if not col_letters or not row_num:
                return '0'
            
            # 将列字母转为列号 (A=1, B=2, ...)
            col_num = 0
            for c in col_letters.upper():
                col_num = col_num * 26 + (ord(c) - ord('A') + 1)
            
            try:
                row_num = int(row_num)
                val = ws.cell(row=row_num, column=col_num).value
                # 如果引用的单元格也是公式，递归计算
                if val and isinstance(val, str) and val.startswith('='):
                    val = _eval_excel_formula(val, row_num, ws)
                return str(val) if val is not None else '0'
            except:
                return '0'
        
        # 替换单元格引用
        expr = re.sub(r'[A-Za-z]+\d+', replace_cell_ref, expr)
        
        # 安全地计算表达式
        try:
            # 只允许基本运算符和数字
            allowed_chars = set('0123456789.+-*/() ')
            if all(c in allowed_chars for c in expr):
                result = eval(expr)
                return result
        except:
            pass
        
        return None

    # ── 1. 读取打包清单记录表（使用 data_only=True 读取缓存值，同时保留公式）──────
    # 注意：面积列可能是公式，需要特殊处理
    wb_record_data = load_workbook(packing_record_file, data_only=True)
    wb_record_formula = load_workbook(packing_record_file, data_only=False)
    ws_record = wb_record_data.active
    ws_record_formula = wb_record_formula.active

    # 提取工程名称：A5 单元格，取 "项目：" 后面的内容
    project_name = ''
    a5_val = ws_record.cell(row=5, column=1).value
    if a5_val:
        a5_str = str(a5_val).strip()
        m = re.search(r'项目[：:]\s*(.+)', a5_str)
        project_name = m.group(1).strip() if m else a5_str

    # 提取部位：E6 单元格，取 "清单号：" 后面的内容
    location = ''
    e6_val = ws_record.cell(row=6, column=5).value
    if e6_val:
        e6_str = str(e6_val).strip()
        m = re.search(r'清单号[：:]\s*(.+)', e6_str)
        location = m.group(1).strip() if m else e6_str

    # 查找记录表表头行（包含"模板编号"的行）
    record_header_row = None
    record_max_col = ws_record.max_column
    for row in range(1, 15):
        for col in range(1, record_max_col + 1):
            cv = ws_record.cell(row=row, column=col).value
            if cv and '模板编号' in str(cv):
                record_header_row = row
                break
        if record_header_row:
            break

    if not record_header_row:
        wb_record_data.close()
        wb_record_formula.close()
        raise ValueError('打包清单记录表中未找到包含"模板编号"的表头行')
    
    # 建立列名 → 列号映射
    # 原始生产单表头可能跨两行（第8行为大类名，第9行为子列名）
    # 策略：扫描 表头行 及其后连续的空"模板编号"行，合并所有非空列名
    record_col_map = {}

    def _collect_header_row(row_idx):
        """收集某行的 列号→列名 映射（跳过空值）"""
        for col in range(1, record_max_col + 1):
            cv = ws_record.cell(row=row_idx, column=col).value
            if cv and str(cv).strip():
                name = str(cv).strip()
                # 优先保留先扫描到的，同时建立 列号→列名 的反向映射用于后续数据读取
                if name not in record_col_map:
                    record_col_map[name] = col
                # 同时记录列号到列名的映射（用于后续通过列号查找列名）
                if col not in record_col_map:
                    record_col_map[f"_col_{col}"] = name

    # 先收集找到"模板编号"的那一行
    _collect_header_row(record_header_row)

    # 再收集紧接下来最多2行（处理双行表头），直到遇到有实际数据的行为止
    for extra_row in range(record_header_row + 1, record_header_row + 3):
        if extra_row > ws_record.max_row:
            break
        # 检查该行是否是数据行（模板编号列有非空值则停止）
        tmpl_col_check = record_col_map.get('模板编号')
        if tmpl_col_check:
            v = ws_record.cell(row=extra_row, column=tmpl_col_check).value
            if v is not None and str(v).strip() not in ('', 'nan', 'none'):
                # 是数据行，不再收集表头
                break
        _collect_header_row(extra_row)

    # 数据起始行：从表头行后找到第一行"模板编号"非空的行
    # 注意：表头下方可能有单位行和空行，需要跳过
    record_data_start = None
    tmpl_col_check = record_col_map.get('模板编号')
    if tmpl_col_check:
        for check_row in range(record_header_row + 1, ws_record.max_row + 1):
            v = ws_record.cell(row=check_row, column=tmpl_col_check).value
            if v is not None and str(v).strip() not in ('', 'nan', 'none'):
                # 找到第一个有模板编号的行，这就是数据起始行
                record_data_start = check_row
                break
    
    # 如果没找到，默认从表头行后第3行开始（跳过单位行和空行）
    if record_data_start is None:
        record_data_start = record_header_row + 3
    while record_data_start <= ws_record.max_row:
        tmpl_col = record_col_map.get('模板编号')
        if tmpl_col:
            v = ws_record.cell(row=record_data_start, column=tmpl_col).value
            if v is not None and str(v).strip() not in ('', 'nan', 'none'):
                break
        record_data_start += 1

    print(f"[DEBUG] Data start row: {record_data_start}, total rows: {ws_record.max_row}")
    
    # 使用 streamlit 显示调试信息（如果可用）
    try:
        import streamlit as st
        st.write(f"数据起始行: {record_data_start}, 总行数: {ws_record.max_row}")
    except:
        pass

    def _get_record_col(name):
        """获取记录表中某列的列号，支持模糊匹配"""
        # 精确匹配
        if name in record_col_map:
            val = record_col_map[name]
            # 确保返回的是列号（整数），而不是列名字符串
            if isinstance(val, int):
                return val
        # 模糊匹配：查找包含目标名称的列名（只检查真正的列名，跳过 _col_XX 内部键）
        for k, v in record_col_map.items():
            # 跳过内部键
            if k.startswith('_col_'):
                continue
            if name in k or k in name:
                # v 应该是列号（整数）
                if isinstance(v, int):
                    return v
        return None

    # ── 2. 从打包清单记录表读取数据，构建目标表行列表 ─────────────────────────
    OUTPUT_COLUMNS = [
        '打印序号', '规格名称', '宽度', '类型', '长度', '备注',
        '主板', '数量', '图号', '开料尺寸', '异形标准',
        '单件面积', '总面积', '单件重量', '总重量',
        '工程名称', '模板类型', '清单原始序号', '部位', '安装编号'
    ]

    # 源列映射关系（打包清单记录表列名 → 目标列）
    src_col_serial_no    = _get_record_col('序号')      # 清单原始序号
    src_col_template_no  = _get_record_col('模板编号')  # 规格名称
    src_col_width        = _get_record_col('宽度')      # 宽度
    src_col_type         = _get_record_col('规格')      # 类型
    src_col_length       = _get_record_col('长度')      # 长度
    src_col_remark       = _get_record_col('异形标志')  # 备注
    src_col_qty          = _get_record_col('数量')      # 数量
    src_col_record       = _get_record_col('记录')      # 模板类型
    src_col_install_no   = _get_record_col('安装编号')  # 安装编号
    
    # 直接扫描所有列名，查找面积相关列（处理可能的换行符、空格等）
    # 只扫描真正的列名（排除 _col_XX 这样的内部键）
    src_col_single_area = None
    src_col_area = None
    
    print(f"[DEBUG] Searching for area column, record_col_map entries: {len(record_col_map)}")
    
    for col_name, col_idx in record_col_map.items():
        # 跳过内部键（如 _col_1, _col_2 等）
        if col_name.startswith('_col_'):
            continue
        
        # 清理列名：去除空格、换行符，统一括号
        clean_name = col_name.replace(' ', '').replace('\n', '').replace('\r', '').replace('（', '(').replace('）', ')').strip()
        
        # 查找单件面积列
        if '单件面积' in clean_name:
            src_col_single_area = col_idx
        
        # 查找总面积列（排除单件面积）- 匹配纯"面积"或"面积(m²)"等
        elif '面积' in clean_name and '单件' not in clean_name:
            src_col_area = col_idx
    
    rows_data = []
    
    for row_idx in range(record_data_start, ws_record.max_row + 1):
        # 获取模板编号，空行跳过
        tmpl_no = ''
        if src_col_template_no:
            v = ws_record.cell(row=row_idx, column=src_col_template_no).value
            if v is not None:
                tmpl_no = str(v).strip()
        
        if not tmpl_no or tmpl_no.lower() in ('', 'nan', 'none'):
            continue

        def _safe_get(col, as_num=False, is_area=False):
            """安全获取单元格值，直接原样返回数值"""
            if not col:
                return ''
            cell = ws_record.cell(row=row_idx, column=col)
            v = cell.value
            
            # 处理 None
            if v is None:
                return ''
            
            # 直接原样返回数值，不做任何转换
            try:
                # 如果是数字，直接返回
                if isinstance(v, (int, float)):
                    return round(v, 2) if as_num else str(round(v, 2))
                # 如果是字符串，尝试转为数字
                s = str(v).strip()
                if s:
                    f = float(s)
                    return round(f, 2) if as_num else str(round(f, 2))
            except (ValueError, TypeError):
                return s if isinstance(v, str) else str(v)
            return ''
            if s.lower() in ('nan', 'none', ''):
                return ''
            if as_num:
                try:
                    f = float(s)
                    # 面积字段特殊处理：如果值很大，可能是被乘以了10000
                    if is_area and f > 1000:
                        # 尝试除以10000还原真实面积（如91000 -> 9.1）
                        candidate = f / 10000
                        if 0.001 < candidate < 100:
                            return round(candidate, 2)
                        # 如果不行，尝试其他除数
                        for divisor in [1000, 100, 10]:
                            candidate = f / divisor
                            if 0.001 < candidate < 100:
                                return round(candidate, 2)
                        return ''
                    return int(f) if f == int(f) else f
                except (ValueError, TypeError):
                    return ''
            return s

        # 安装编号：直接从打包清单记录表读取
        install_no = ''
        if src_col_install_no:
            v = ws_record.cell(row=row_idx, column=src_col_install_no).value
            if v is not None:
                install_no = str(v).strip()

        # 单件面积：从记录表对应列读取，支持公式计算
        single_area_val = ''
        if src_col_single_area:
            # 先尝试从 data_only 工作表读取（已计算的值）
            v = ws_record.cell(row=row_idx, column=src_col_single_area).value
            # 如果为空，尝试从公式工作表读取公式并计算
            if v is None:
                formula_cell = ws_record_formula.cell(row=row_idx, column=src_col_single_area)
                formula = formula_cell.value
                if formula and isinstance(formula, str) and formula.startswith('='):
                    v = _eval_excel_formula(formula, row_idx, ws_record_formula)
            # DEBUG: 打印第一行数据的面积值
            if row_idx == record_data_start:
                print(f"[DEBUG] Row {row_idx} single area value: {v}, type: {type(v)}")
            if v is not None:
                try:
                    # 直接转为数字，保留4位小数（避免精度丢失）
                    single_area_val = round(float(v), 4)
                except (ValueError, TypeError):
                    single_area_val = str(v).strip() if str(v).strip() else ''
        
        # 总面积：从记录表对应列读取，支持公式计算
        total_area_val = ''
        if src_col_area:
            # 先尝试从 data_only 工作表读取（已计算的值）
            v = ws_record.cell(row=row_idx, column=src_col_area).value
            # 如果为空，尝试从公式工作表读取公式并计算
            if v is None:
                formula_cell = ws_record_formula.cell(row=row_idx, column=src_col_area)
                formula = formula_cell.value
                if formula and isinstance(formula, str) and formula.startswith('='):
                    v = _eval_excel_formula(formula, row_idx, ws_record_formula)
            # DEBUG: 打印第一行数据的面积值
            if row_idx == record_data_start:
                print(f"[DEBUG] Row {row_idx} total area value: {v}, type: {type(v)}")
            if v is not None:
                try:
                    # 直接转为数字，保留4位小数（避免精度丢失）
                    total_area_val = round(float(v), 4)
                except (ValueError, TypeError):
                    total_area_val = str(v).strip() if str(v).strip() else ''

        row = {
            '规格名称':    tmpl_no,
            '宽度':        _safe_get(src_col_width, as_num=True),
            '类型':        _safe_get(src_col_type),
            '长度':        _safe_get(src_col_length, as_num=True),
            '备注':        _safe_get(src_col_remark),
            '主板':        '',
            '数量':        _safe_get(src_col_qty, as_num=True),
            '图号':        '新',
            '开料尺寸':    '',
            '异形标准':    '',
            '单件面积':    single_area_val,
            '总面积':      total_area_val,
            '单件重量':    '',
            '总重量':      '',
            '工程名称':    project_name,
            '模板类型':    _safe_get(src_col_record),
            '清单原始序号': _safe_get(src_col_serial_no),
            '部位':        location,
            '安装编号':    install_no,
        }
        rows_data.append(row)

    wb_record_data.close()
    wb_record_formula.close()

    # ── 4. 写出目标 Excel ─────────────────────────────────────────
    out_wb = Workbook()
    out_ws = out_wb.active
    out_ws.title = '导入标签系统数据表'

    # 表头样式
    header_font   = Font(name='微软雅黑', bold=True, size=10)
    header_fill   = PatternFill(fill_type='solid', fgColor='D9E1F2')
    header_align  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin_side     = Side(style='thin')
    thin_border   = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    data_align    = Alignment(horizontal='center', vertical='center')
    data_font     = Font(name='微软雅黑', size=10)

    # 写表头
    for col_idx, col_name in enumerate(OUTPUT_COLUMNS, start=1):
        cell = out_ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    # 设置列宽
    col_widths = {
        '打印序号': 8, '规格名称': 22, '宽度': 8, '类型': 8, '长度': 10,
        '备注': 12, '主板': 8, '数量': 8, '图号': 6, '开料尺寸': 10,
        '异形标准': 10, '单件面积': 10, '总面积': 10, '单件重量': 10,
        '总重量': 10, '工程名称': 20, '模板类型': 15, '清单原始序号': 12,
        '部位': 12, '安装编号': 15,
    }
    for col_idx, col_name in enumerate(OUTPUT_COLUMNS, start=1):
        col_letter = get_column_letter(col_idx)
        out_ws.column_dimensions[col_letter].width = col_widths.get(col_name, 12)

    # 冻结首行
    out_ws.freeze_panes = 'A2'

    # 按"模板类型"升序排序
    rows_data.sort(key=lambda x: str(x.get('模板类型', '')))

    # 排序后重新生成打印序号（从1开始自然递增）
    for idx, row_data in enumerate(rows_data, start=1):
        row_data['打印序号'] = idx

    # 写数据行
    for row_idx, row_data in enumerate(rows_data, start=2):
        for col_idx, col_name in enumerate(OUTPUT_COLUMNS, start=1):
            val = row_data.get(col_name, '')
            cell = out_ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = data_font
            cell.alignment = data_align
            cell.border = thin_border

    # ── 4. 保存 ──────────────────────────────────────────────────
    output_path = Path(output_dir) / '导入标签系统数据表.xlsx'
    out_wb.save(str(output_path))
    out_wb.close()

    stats = {
        'total_rows':         len(rows_data),
        'project_name':       project_name,
        'location':           location,
    }

    # ── 5. 数量校验与缺失补偿 ─────────────────────────────────────────────────
    # 规则：只有"模板编号"有内容的行才算有效行
    # 按（模板编号 + 安装编号）唯一标识一行，按模板编号匹配
    # 
    # 重要：优先读取 Sheet1（如果存在），因为 Sheet1 包含完整的合并数据
    wb_check = load_workbook(packing_record_file, data_only=True)
    
    # 检测是否为 Sheet1 结构（只有模板编号和数量两列）
    is_sheet1_mode = False
    if 'Sheet1' in wb_check.sheetnames:
        ws_check = wb_check['Sheet1']
        header_row1 = ws_check.cell(row=1, column=1).value
        header_row2 = ws_check.cell(row=1, column=2).value
        # Sheet1 的表头是"模板编号"和"数量"
        if header_row1 and '模板编号' in str(header_row1) and header_row2 and '数量' in str(header_row2):
            is_sheet1_mode = True
            print("[INFO] Step 5 使用 Sheet1 模式进行数量校验（简化结构）")
    
    if not is_sheet1_mode:
        ws_check = wb_check.active
        
        # 找表头行
        check_header_row = None
        for row in range(1, ws_check.max_row + 1):
            has_seq = any('序号' in str(ws_check.cell(row=row, column=c).value or '') for c in range(1, 10))
            if has_seq:
                check_header_row = row
                break

        def _find_col(ws_obj, keyword, start_row=1, max_col=30):
            for col in range(1, max_col + 1):
                v = ws_obj.cell(row=start_row, column=col).value
                if v and keyword in str(v):
                    return col
            return None

        check_seq_col     = _find_col(ws_check, '序号',     check_header_row)
        check_install_col = _find_col(ws_check, '安装编号', check_header_row)
        check_tmpl_col    = _find_col(ws_check, '模板编号', check_header_row)
        check_qty_col     = _find_col(ws_check, '数量',     check_header_row)
        check_type_col    = _find_col(ws_check, '规格',     check_header_row) or _find_col(ws_check, '类型', check_header_row)
        check_width_col   = _find_col(ws_check, '宽度',     check_header_row)
        check_len_col     = _find_col(ws_check, '长度',     check_header_row)

        # ── 收集打包清单有效行（模板编号必须有内容）───────────────────────
        packing_rows = []  # [{tmpl, install, seq, qty, width, type, length}, ...]
        packing_total_qty = 0
        data_start = check_header_row + 1
        for r in range(data_start, ws_check.max_row + 1):
            tmpl_raw = ws_check.cell(row=r, column=check_tmpl_col).value if check_tmpl_col else None
            tmpl = str(tmpl_raw).strip() if tmpl_raw is not None else ''
            # 模板编号必须有内容才算有效
            if not tmpl or tmpl.lower() in ('nan', 'none', ''):
                continue
            seq_v = ws_check.cell(row=r, column=check_seq_col).value if check_seq_col else None
            seq = str(seq_v).strip() if seq_v is not None else ''
            install = str(ws_check.cell(row=r, column=check_install_col).value or '').strip() if check_install_col else ''
            qty_raw = ws_check.cell(row=r, column=check_qty_col).value if check_qty_col else None
            try:
                qty = int(qty_raw) if qty_raw is not None else 1
            except (ValueError, TypeError):
                qty = 1
            packing_total_qty += qty
            width_v = ws_check.cell(row=r, column=check_width_col).value if check_width_col else None
            width   = str(int(float(str(width_v)))) if width_v is not None else ''
            type_v  = ws_check.cell(row=r, column=check_type_col).value  if check_type_col  else None
            typ     = str(type_v).strip() if type_v is not None else ''
            len_v   = ws_check.cell(row=r, column=check_len_col).value   if check_len_col   else None
            length  = str(int(float(str(len_v)))) if len_v is not None else ''
            packing_rows.append({
                'tmpl': tmpl, 'install': install, 'seq': seq, 'qty': qty,
                'width': width, 'type': typ, 'length': length,
            })
    else:
        # Sheet1 简化模式：只读取模板编号和数量列
        packing_rows = []  # [{tmpl, install, seq, qty, width, type, length}, ...]
        packing_total_qty = 0
        for r in range(2, ws_check.max_row + 1):
            tmpl_raw = ws_check.cell(row=r, column=1).value  # A列：模板编号
            tmpl = str(tmpl_raw).strip() if tmpl_raw is not None else ''
            if not tmpl or tmpl.lower() in ('nan', 'none', ''):
                continue
            qty_raw = ws_check.cell(row=r, column=2).value  # B列：数量
            try:
                qty = int(qty_raw) if qty_raw is not None else 0
            except (ValueError, TypeError):
                qty = 0
            packing_total_qty += qty
            packing_rows.append({
                'tmpl': tmpl, 'install': '', 'seq': '', 'qty': qty,
                'width': '', 'type': '', 'length': '',
            })
    
    wb_check.close()

    # ── 收集标签表有效行（规格名称/模板编号必须有内容）──────────────────
    wb_label = load_workbook(str(output_path), data_only=True)
    ws_label  = wb_label.active

    label_seq_col     = None
    label_install_col  = None
    label_tmpl_col     = None
    label_qty_col      = None
    label_width_col    = None
    label_type_col     = None
    label_len_col      = None
    for col in range(1, ws_label.max_column + 1):
        v = ws_label.cell(row=1, column=col).value
        if not v:
            continue
        vn = str(v).strip()
        if '清单原始序号' in vn and not label_seq_col:     label_seq_col     = col
        if '安装编号'     in vn and not label_install_col: label_install_col = col
        if '规格名称'     in vn and not label_tmpl_col:    label_tmpl_col    = col
        if '数量'        in vn and not label_qty_col:      label_qty_col     = col
        if '宽度'        in vn and not label_width_col:    label_width_col   = col
        if '类型'        in vn and not label_type_col:     label_type_col    = col
        if '长度'        in vn and not label_len_col:      label_len_col     = col

    label_rows = []  # [{tmpl, install, seq, qty, width, type, length}, ...]
    label_total_qty = 0
    for r in range(2, ws_label.max_row + 1):
        tmpl_raw = ws_label.cell(row=r, column=label_tmpl_col).value if label_tmpl_col else None
        tmpl = str(tmpl_raw).strip() if tmpl_raw is not None else ''
        # 模板编号必须有内容才算有效
        if not tmpl or tmpl.lower() in ('nan', 'none', ''):
            continue
        seq_v = ws_label.cell(row=r, column=label_seq_col).value if label_seq_col else None
        seq = str(seq_v).strip() if seq_v is not None else ''
        install = str(ws_label.cell(row=r, column=label_install_col).value or '').strip() if label_install_col else ''
        qty_raw = ws_label.cell(row=r, column=label_qty_col).value if label_qty_col else None
        try:
            qty = int(float(str(qty_raw))) if qty_raw not in (None, '') else 0
        except (ValueError, TypeError):
            qty = 0
        label_total_qty += qty
        width = str(ws_label.cell(row=r, column=label_width_col).value or '').strip() if label_width_col else ''
        typ   = str(ws_label.cell(row=r, column=label_type_col).value  or '').strip() if label_type_col  else ''
        length = str(ws_label.cell(row=r, column=label_len_col).value   or '').strip() if label_len_col   else ''
        label_rows.append({
            'tmpl': tmpl, 'install': install, 'seq': seq, 'qty': qty,
            'width': width, 'type': typ, 'length': length,
        })
    wb_label.close()

    # ── 对比找出缺失记录 ───────────────────────────────────────────
    # 匹配规则：安装编号相同，或模板编号相同（允许空格差异）
    def _norm(s):
        return s.replace(' ', '').replace('\t', '').replace('\n', '').replace('\r', '')

    missing_rows = []
    diff = packing_total_qty - label_total_qty
    if diff != 0:
        print(f"[WARN] 数量不一致：打包清单={packing_total_qty}, 标签表={label_total_qty}, 差={diff}")
        # 遍历打包清单的每一行，在标签表中找匹配
        for p in packing_rows:
            matched = False
            for l in label_rows:
                # 安装编号精确匹配，或模板编号去除空格后匹配
                if (p['install'] and l['install'] == p['install']) or \
                   (_norm(p['tmpl']) and _norm(l['tmpl']) == _norm(p['tmpl'])):
                    matched = True
                    break
            if not matched:
                missing_rows.append(p)
        if missing_rows:
            print(f"[WARN] 找到 {len(missing_rows)} 条缺失记录，准备追加到标签表末尾")

    # 如果有缺失，追加到标签表并生成漏报明细
    missing_file_path = None
    if missing_rows:
        # ── 追加到标签表末尾 ──────────────────────────
        wb_fix = load_workbook(str(output_path))
        ws_fix  = wb_fix.active

        header_font   = Font(name='微软雅黑', bold=True, size=10)
        header_fill   = PatternFill(fill_type='solid', fgColor='D9E1F2')
        header_align  = Alignment(horizontal='center', vertical='center', wrap_text=True)
        thin_side     = Side(style='thin')
        thin_border   = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        data_align    = Alignment(horizontal='center', vertical='center')
        data_font     = Font(name='微软雅黑', size=10)

        next_print_seq = ws_fix.max_row  # 最后一行打印序号

        for m in missing_rows:
            next_print_seq += 1
            new_row = ws_fix.max_row + 1
            # 安装编号 → 强制写入
            if label_install_col:
                ws_fix.cell(row=new_row, column=label_install_col, value=m['install'])
            # 规格名称（模板编号）
            if label_tmpl_col:
                ws_fix.cell(row=new_row, column=label_tmpl_col, value=m['tmpl'])
            # 数量
            if label_qty_col:
                ws_fix.cell(row=new_row, column=label_qty_col, value=m['qty'])
            # 清单原始序号
            if label_seq_col:
                ws_fix.cell(row=new_row, column=label_seq_col, value=m['seq'])
            # 宽度、类型、长度
            if label_width_col and m['width']:
                try:
                    ws_fix.cell(row=new_row, column=label_width_col, value=int(m['width']))
                except (ValueError, TypeError):
                    ws_fix.cell(row=new_row, column=label_width_col, value=m['width'])
            if label_type_col and m['type']:
                ws_fix.cell(row=new_row, column=label_type_col, value=m['type'])
            if label_len_col and m['length']:
                try:
                    ws_fix.cell(row=new_row, column=label_len_col, value=int(m['length']))
                except (ValueError, TypeError):
                    ws_fix.cell(row=new_row, column=label_len_col, value=m['length'])
            # 打印序号（追加到最后一列之后，或第一列）
            if label_seq_col:
                ws_fix.cell(row=new_row, column=1, value=next_print_seq)
            # 图号
            if label_qty_col:
                for col in range(1, ws_fix.max_column + 1):
                    if str(ws_fix.cell(row=1, column=col).value or '') == '图号':
                        ws_fix.cell(row=new_row, column=col, value='新')
                        break
            # 应用格式
            for col in range(1, ws_fix.max_column + 1):
                cell = ws_fix.cell(row=new_row, column=col)
                if not cell.font:
                    cell.font = data_font
                if not cell.alignment:
                    cell.alignment = data_align
                if not cell.border:
                    cell.border = thin_border

        wb_fix.save(str(output_path))
        wb_fix.close()
        print(f"[INFO] 已将 {len(missing_rows)} 条缺失记录追加到标签表")

        # ── 生成漏报明细Excel ─────────────────────────
        missing_file_path = str(Path(output_dir) / '缺失数据明细.xlsx')
        wb_m = Workbook()
        ws_m  = wb_m.active
        ws_m.title = '缺失数据明细'
        miss_headers = ['清单原始序号', '安装编号', '规格名称（模板编号）', '数量', '宽度', '类型', '长度', '备注']
        for ci, h in enumerate(miss_headers, 1):
            c = ws_m.cell(row=1, column=ci, value=h)
            c.font = header_font
            c.fill = header_fill
            c.alignment = header_align
            c.border = thin_border
        for ri, m in enumerate(missing_rows, 2):
            vals = [m['seq'], m['install'], m['tmpl'], m['qty'],
                    m['width'], m['type'], m['length'], '']
            for ci, v in enumerate(vals, 1):
                c = ws_m.cell(row=ri, column=ci, value=v)
                c.font = data_font
                c.alignment = data_align
                c.border = thin_border
        # 设置列宽
        miss_col_widths = [15, 20, 30, 8, 8, 8, 10, 15]
        for ci, w in enumerate(miss_col_widths, 1):
            ws_m.column_dimensions[get_column_letter(ci)].width = w
        ws_m.freeze_panes = 'A2'
        wb_m.save(missing_file_path)
        wb_m.close()
        print(f"[INFO] 已生成缺失明细：{missing_file_path}")

    # 更新统计信息
    stats['packing_total_qty'] = packing_total_qty
    stats['label_total_qty']   = label_total_qty
    stats['missing_count']     = len(missing_rows)
    stats['missing_file']      = missing_file_path
    stats['missing_rows']      = missing_rows  # 供UI渲染

    return str(output_path), stats


def extract_template_card_map_from_logistics_cards(logistics_card_files: list) -> dict:
    """
    从已生成的物流卡文件中提取模板编号到物流卡信息的映射
    
    Args:
        logistics_card_files: 物流卡文件路径列表
        
    Returns:
        模板编号到物流卡信息的映射 {模板编号: {'template_type': str, 'number': str}}
    """
    from openpyxl import load_workbook
    
    template_card_map = {}
    
    for file_path in logistics_card_files:
        try:
            wb = load_workbook(file_path)
            
            for sheet in wb.worksheets:
                # 从sheet名称或A4单元格获取模板类型
                template_type = ''
                a4_value = sheet.cell(row=4, column=1).value
                if a4_value:
                    template_type = _extract_template_type(a4_value)
                
                # 动态扫描前10行，查找"编号"标签右边的单元格获取编号
                # 与 _fill_header_meta 写入逻辑保持一致
                number = ''
                try:
                    for r in sheet.iter_rows(min_row=1, max_row=10):
                        for c in r:
                            val = str(c.value).strip() if c.value else ''
                            if ('编号' in val
                                    and '规格' not in val
                                    and '型材' not in val
                                    and '图' not in val
                                    and '序' not in val):
                                right_cell = sheet.cell(row=c.row, column=c.column + 1)
                                if right_cell.value is not None:
                                    candidate = str(right_cell.value).strip()
                                    if candidate and candidate.lower() not in ('none', 'nan', ''):
                                        number = candidate
                                        break
                        if number:
                            break
                    # 兼容旧格式：若动态扫描未找到，尝试 M2（旧版固定位置）
                    if not number:
                        number = str(sheet['M2'].value) if sheet['M2'].value else ''
                except Exception:
                    pass
                
                # 查找表头行和"规格名称"列（物流卡中模板编号在规格名称列）
                header_row = None
                spec_name_col = None
                for row in range(1, 15):
                    for col in range(1, 15):
                        cell_value = sheet.cell(row=row, column=col).value
                        if cell_value and ('规格名称' in str(cell_value) or '模板编号' in str(cell_value)):
                            header_row = row
                            spec_name_col = col
                            break
                    if header_row:
                        break
                
                if not header_row or not spec_name_col:
                    continue
                
                # 提取数据行的模板编号
                data_start = header_row + 1
                for row_idx in range(data_start, sheet.max_row + 1):
                    val = sheet.cell(row=row_idx, column=spec_name_col).value
                    if val is not None:
                        # 标准化：去除首尾空格，多个空格合并为一个
                        template_no = ' '.join(str(val).strip().split())
                        # 过滤无效值
                        if template_no and template_no.lower() not in ('nan', 'none', '', '规格名称', '模板编号'):
                            # 只保留非纯数字的有效模板编号（移除长度限制，支持DP、GY等短模板编号）
                            if len(template_no) >= 2 and not template_no.replace('.', '').replace('-', '').replace(' ', '').isdigit():
                                # 同一模板编号出现在多个物流卡中时，累加编号（用分号分隔）
                                if template_no not in template_card_map:
                                    template_card_map[template_no] = {
                                        'template_type': template_type,
                                        'number': number
                                    }
                                else:
                                    # 累加编号，避免重复
                                    existing_number = template_card_map[template_no]['number']
                                    if number and number != existing_number:
                                        # 检查是否已经包含该编号（用分号分隔的情况）
                                        if number not in existing_number:
                                            template_card_map[template_no]['number'] = f"{existing_number}; {number}"
                                        # 如果编号相同但模板类型不同，也要更新
                                        elif template_type and template_type != template_card_map[template_no]['template_type']:
                                            template_card_map[template_no]['template_type'] = template_type
            
            wb.close()
        except Exception as e:
            # 安全打印，避免Windows编码问题
            err_str = str(e).encode('utf-8', errors='replace').decode('utf-8', errors='replace')
            print(f"[WARN] Failed to read logistics card file {file_path}: {err_str}")
            continue
    
    return template_card_map


def standardize_packing_list(packing_file: str, output_dir: str) -> tuple:
    """
    生成标准化打包清单：清理无效行后保存

    无效行判断规则：
    1. 跨10+列合并 + 值为None或空
    2. 跨10+列合并 + 含"区"
    3. 跨10+列合并 + 纯数字
    4. 模板编号内容为空

    Args:
        packing_file: 打包清单文件路径
        output_dir: 输出目录

    Returns:
        (输出文件路径, 统计信息dict)
    """
    wb = load_workbook(packing_file)
    ws = wb.active

    # ── 1. 查找"模板编号"列 ──────────────────────────────────────
    template_no_col = None
    header_row = None

    for row in range(1, min(ws.max_row + 1, 20)):
        for col in range(1, ws.max_column + 1):
            cell_val = ws.cell(row=row, column=col).value
            if cell_val and '模板编号' in str(cell_val):
                template_no_col = col
                header_row = row
                break
        if template_no_col:
            break

    if template_no_col is None:
        wb.close()
        raise ValueError("未找到'模板编号'列")

    # ── 2. 构建跨10+列合并区域的行映射 ───────────────────────────
    merge_range_map = {}
    for mr in ws.merged_cells.ranges:
        if mr.max_col >= 10:
            for r in range(mr.min_row, mr.max_row + 1):
                merge_range_map[r] = mr

    # ── 3. 确定数据起始行 ──────────────────────────────────────
    data_start_row = header_row + 1
    while data_start_row <= ws.max_row:
        val = ws.cell(row=data_start_row, column=template_no_col).value
        if val:
            break
        data_start_row += 1

    # ── 4. 收集需要删除的行 ─────────────────────────────────────
    rows_to_delete = []
    total_rows = 0
    deleted_rows = 0

    for row_idx in range(data_start_row, ws.max_row + 1):
        total_rows += 1
        is_invalid = False

        # 条件1-3: 跨10+列合并行的特殊判断
        if row_idx in merge_range_map:
            mr = merge_range_map[row_idx]
            if mr.max_col >= 10:
                main_val = ws.cell(row=row_idx, column=mr.min_col).value
                val_str = str(main_val).strip() if main_val is not None else ''

                # 跨10+列合并 + 值为None或空
                if main_val is None or val_str == '':
                    is_invalid = True
                # 跨10+列合并 + 含"区"
                elif '区' in val_str:
                    is_invalid = True
                # 跨10+列合并 + 纯数字
                elif val_str.replace('.', '').replace('-', '').replace(' ', '').isdigit():
                    is_invalid = True

        # 条件4: 模板编号为空
        if not is_invalid:
            val = ws.cell(row=row_idx, column=template_no_col).value
            if val is None or str(val).strip() == '':
                is_invalid = True

        if is_invalid:
            rows_to_delete.append(row_idx)
            deleted_rows += 1

    # ── 5. 删除无效行（倒序删除，避免行号变化） ─────────────────
    rows_to_delete.sort(reverse=True)
    for row_idx in rows_to_delete:
        # 先解除该行的合并区域
        for mr in list(ws.merged_cells.ranges):
            if mr.min_row == row_idx:
                ws.unmerge_cells(str(mr))
                break
        ws.delete_rows(row_idx)

    # ── 6. 保存 ────────────────────────────────────────────────
    output_path = Path(output_dir) / '标准化打包清单.xlsx'
    wb.save(str(output_path))
    wb.close()

    stats = {
        'total_rows': total_rows,
        'deleted_rows': deleted_rows,
        'remaining_rows': total_rows - deleted_rows,
    }
    return str(output_path), stats
