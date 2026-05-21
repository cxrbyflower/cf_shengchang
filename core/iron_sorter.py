"""
铁件排单引擎
核心逻辑：
- 表头固定在第9行，数据从第10行开始
- 读取所有数据行，按排单规则重新排序
- 在第9行末尾追加"排单标识"列头
- 将重排后的数据写回 Excel（覆盖原数据区域），同时填写排单标识
- 输出文件名：原文件名 + "_排单.xlsx"，供用户下载
"""
import re
import copy
import shutil
from pathlib import Path
from collections import defaultdict

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook

from .iron_classifier import (
    detect_category,
    detect_bl_position,
    detect_bl_staircase_label,
    extract_zone_letter,
    get_bl_spec_group,
    is_bl_yixing,
    is_dm_yixing,
    make_bl_identifier_wall,
    make_bl_identifier_other,
    make_dm_identifier,
)

# 表头固定行号
HEADER_ROW = 9
DATA_START_ROW = 10


# ============================================================
# 工具：合并单元格安全写入
# ============================================================

def _is_merged_slave(ws, row: int, col: int) -> bool:
    """
    判断 (row, col) 是否是某合并区域的从属格（非起始格）
    openpyxl 中，从属格返回 MergedCell，写入会抛异常
    """
    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_row <= row <= merged_range.max_row:
            if merged_range.min_col <= col <= merged_range.max_col:
                # 起始格可以写，从属格跳过
                if row == merged_range.min_row and col == merged_range.min_col:
                    return False
                return True
    return False


def _row_has_horizontal_merge(ws, row: int, min_col: int = 1, max_col: int = 15) -> bool:
    """
    判断第 row 行是否存在横向合并（列跨度 >= 2）
    只要该行在 min_col~max_col 范围内是任何横向合并区域的一部分（起始格或从属格），就判定为无效
    """
    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_row <= row <= merged_range.max_row:
            # 只看min_col~max_col范围内的合并
            if merged_range.min_col <= max_col and merged_range.max_col >= min_col:
                # 跨列横向合并（至少2列）
                if merged_range.min_col != merged_range.max_col:
                    return True
    return False


def _is_in_merged_range(ws, row: int, col: int) -> bool:
    """
    判断 (row, col) 是否位于任何合并区域内（包括起始格和从属格）
    """
    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_row <= row <= merged_range.max_row:
            if merged_range.min_col <= col <= merged_range.max_col:
                return True
    return False


# ============================================================
# 工具：查找关键列（在第9行搜索）
# ============================================================

def _find_col_by_header(ws, *keywords) -> int | None:
    """
    在第9行中查找包含任意 keyword 的列，返回列索引（1-based）
    """
    for c in range(1, ws.max_column + 1):
        val = str(ws.cell(row=HEADER_ROW, column=c).value or '').strip()
        for kw in keywords:
            if kw in val:
                return c
    return None


def _find_zone_col(ws) -> int | None:
    return _find_col_by_header(ws, '背楞区号', '区号')


def _find_spec_col(ws) -> int | None:
    return _find_col_by_header(ws, '规格', '背楞规格', '铁件规格')


def _find_bl_name_col(ws) -> int | None:
    return _find_col_by_header(ws, '背楞名称', '名称')


# ============================================================
# 工具：读取/写回行数据（处理合并单元格）
# ============================================================

def _read_all_data_rows(ws, bl_name_col: int | None) -> list[dict]:
    """
    读取从 DATA_START_ROW 到 max_row 的所有非全空行。

    有效行判定（必须同时满足）：
    1. B列（背楞名称）有内容
    2. B列不是合并从属格
    3. 该行不存在横向合并（A-O列范围内，合并跨度≥2列）
       → 如 A-O 合并行（标题行、分隔行）视为无效

    - 有效行参与排序并填充排单标识
    - 无效行按原顺序保留，但不填充标识

    返回列表，每项为：
    {
        'orig_row': int,          # 原始行号
        'cells': {col: value},    # 各列的值
        'valid': bool,            # 是否为有效行
    }
    """
    col_b = bl_name_col or 2  # 默认第2列
    merge_check_min_col = 1   # A列
    merge_check_max_col = 15  # O列

    rows = []
    for r in range(DATA_START_ROW, ws.max_row + 1):
        cells = {}
        has_data = False

        # 判定1：B列是否为合并从属格
        b_is_merged_slave = _is_merged_slave(ws, r, col_b)

        # 判定2：读取B列内容
        b_val = None
        if not b_is_merged_slave:
            try:
                b_val = ws.cell(row=r, column=col_b).value
            except Exception:
                b_val = None

        # 判定3：该行是否存在横向合并（A-O列范围）
        has_h_merge = _row_has_horizontal_merge(
            ws, r, merge_check_min_col, merge_check_max_col
        )

        # 全表单元格读取
        for c in range(1, ws.max_column + 1):
            if _is_merged_slave(ws, r, c):
                cells[c] = None
                continue
            val = None
            try:
                val = ws.cell(row=r, column=c).value
            except Exception:
                val = None
            cells[c] = val
            if val is not None and str(val).strip() not in ('', 'None'):
                has_data = True

        if has_data:
            # 有效行条件：B列有内容 + B列非合并从属格 + 无横向合并
            b_has_content = (
                b_val is not None
                and str(b_val).strip() not in ('', 'None')
            )
            is_valid = b_has_content and not b_is_merged_slave and not has_h_merge
            rows.append({'orig_row': r, 'cells': cells, 'valid': is_valid})

    return rows


def _clear_data_area(ws, num_rows: int):
    """
    清空数据区（DATA_START_ROW 开始的 num_rows 行）
    安全跳过所有合并单元格（包括起始格），避免破坏合并结构
    """
    for r in range(DATA_START_ROW, DATA_START_ROW + num_rows):
        for c in range(1, ws.max_column + 1):
            if _is_in_merged_range(ws, r, c):
                continue  # 跳过所有合并格（起始格+从属格）
            try:
                ws.cell(row=r, column=c).value = None
            except (AttributeError, TypeError):
                pass  # MergedCell 或只读，跳过


def _write_row(ws, target_row: int, cells: dict, label_col: int, identifier: str | None = None):
    """
    将 cells 数据写入 target_row
    - 对所有合并单元格区域（起始格+从属格）都跳过写入数据
    - identifier 有值时，在非合并区域写入"排单标识"列
    - identifier 为 None 时，跳过"排单标识"列（无效行，不填标识）
    - 如果该行存在横向合并（A-O范围），则整行都不写标识（避免标识落入合并行末尾）
    """
    # 判断该行是否存在横向合并（A-O列范围）
    has_horizontal_merge = _row_has_horizontal_merge(ws, target_row, 1, 15)

    # 找到 target_row 行所有需要跳过的合并列范围
    skip_cols = set()
    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_row <= target_row <= merged_range.max_row:
            for c in range(merged_range.min_col, merged_range.max_col + 1):
                skip_cols.add(c)

    for c, val in cells.items():
        if c in skip_cols:
            continue  # 整列都在合并区域内，跳过
        try:
            ws.cell(row=target_row, column=c).value = val
        except (AttributeError, TypeError):
            pass

    # 排单标识列：
    # - identifier 为 None 时不写
    # - 该列是合并列时不写
    # - 该行存在横向合并（A-O范围）时不写（防止标识落入合并行末尾）
    if identifier is not None and label_col not in skip_cols and not has_horizontal_merge:
        try:
            ws.cell(row=target_row, column=label_col).value = identifier
        except (AttributeError, TypeError):
            pass


# ============================================================
# 核心：组装排序后的行列表（附排单标识）
# ============================================================

def _build_sorted_rows_bl(data_rows: list[dict], position: str, staircase_label: str,
                           zone_col: int | None, spec_col: int | None,
                           bl_name_col: int | None) -> tuple[list[tuple], list[str]]:
    """
    背楞排单：对 data_rows 进行排序并分配排单标识
    返回：(sorted_list, logs)
        sorted_list: [(row_dict, identifier), ...]，按最终顺序排列
    """
    logs = []

    # 为每行提取分组信息
    enriched = []
    for row in data_rows:
        cells = row['cells']

        bl_name_val = str(cells.get(bl_name_col or 2, '') or '').strip()
        spec_val = str(cells.get(spec_col, '') or '').strip().upper() if spec_col else ''

        zone_val = ''
        if zone_col:
            zone_val = str(cells.get(zone_col, '') or '').strip()
        else:
            # fallback：遍历行查找含 '-' 且以字母开头的区号格式
            for c_idx, v in cells.items():
                sv = str(v or '').strip()
                if re.match(r'^[A-Za-z]{1,3}\d', sv) and '-' in sv:
                    zone_val = sv
                    break

        zone_letter = extract_zone_letter(zone_val)
        yixing = is_bl_yixing(spec_val, bl_name_val)
        spec_group = get_bl_spec_group(spec_val)

        enriched.append({
            'row': row,
            'bl_name': bl_name_val,
            'spec': spec_val,
            'zone_val': zone_val,
            'zone': zone_letter,
            'yixing': yixing,
            'spec_group': spec_group,
        })

    # ---- 墙背楞：按区号分区，区内先标准后异形，区号自然升序 ----
    if position == '墙':
        by_zone = defaultdict(list)
        for info in enriched:
            by_zone[info['zone'] or '?'].append(info)

        sorted_zones = sorted(by_zone.keys())
        result = []
        group_no = 1

        for zone in sorted_zones:
            zone_rows = sorted(
                by_zone[zone],
                key=lambda x: (int(x['yixing']), x['spec_group'])
            )
            current_gk = None
            current_identifier = None
            for info in zone_rows:
                gk = (int(info['yixing']), info['spec_group'])
                if gk != current_gk:
                    current_gk = gk
                    current_identifier = make_bl_identifier_wall('墙背楞', zone, group_no)
                    group_no += 1
                result.append((info['row'], current_identifier))

        logs.append(f'✅ 墙背楞共分 {group_no - 1} 组')
        return result, logs

    # ---- 其他背楞：先标准后异形，按 spec_group 分组 ----
    else:
        if position == '楼梯' and staircase_label:
            pos_label = f'楼梯{staircase_label}'
        else:
            pos_label = position

        sorted_rows = sorted(
            enriched,
            key=lambda x: (int(x['yixing']), x['spec_group'])
        )

        result = []
        group_no = 1
        current_gk = None
        current_identifier = None

        for info in sorted_rows:
            gk = (int(info['yixing']), info['spec_group'])
            if gk != current_gk:
                current_gk = gk
                current_identifier = make_bl_identifier_other(pos_label, group_no)
                group_no += 1
            result.append((info['row'], current_identifier))

        logs.append(f'✅ {pos_label}背楞共分 {group_no - 1} 组')
        return result, logs


def _build_sorted_rows_dm(data_rows: list[dict],
                           spec_col: int | None) -> tuple[list[tuple], list[str]]:
    """
    吊模铁件排单：先标准后异形
    返回：(sorted_list, logs)
    """
    logs = []
    enriched = []
    for row in data_rows:
        cells = row['cells']
        spec_val = str(cells.get(spec_col, '') or '').strip().upper() if spec_col else ''
        yixing = is_dm_yixing(spec_val)
        enriched.append({'row': row, 'spec': spec_val, 'yixing': yixing})

    sorted_rows = sorted(enriched, key=lambda x: (int(x['yixing']), x['spec']))

    result = []
    group_no = 1
    current_gk = None
    current_identifier = None

    for info in sorted_rows:
        gk = (int(info['yixing']), info['spec'])
        if gk != current_gk:
            current_gk = gk
            current_identifier = make_dm_identifier(group_no)
            group_no += 1
        result.append((info['row'], current_identifier))

    logs.append(f'✅ 吊模铁件共分 {group_no - 1} 组')
    return result, logs


# ============================================================
# 主入口
# ============================================================

def process_iron_order(input_path: str, output_dir: str) -> tuple[str, list[str]]:
    """
    处理一个铁件生产清单文件，生成带排单标识的完成单。

    流程：
    1. 从文件名识别大类和部位
    2. 复制原始文件到输出目录（保留原文件不动）
    3. 打开副本，读取第10行起所有数据行
    4. 按排单规则排序，分配排单标识
    5. 在第9行末尾写入"排单标识"列头
    6. 清空原数据区，按新顺序写回数据，同时写入排单标识
    7. 保存，返回输出路径

    Args:
        input_path: 上传的铁件清单 Excel 路径
        output_dir: 输出目录

    Returns:
        (output_path, logs)
    """
    logs = []
    filename = Path(input_path).stem
    logs.append(f'📄 文件名：{filename}')

    # ---- 1. 识别大类 ----
    category = detect_category(filename)
    logs.append(f'🏷️ 识别大类：{"背楞" if category == "bl" else "吊模铁件" if category == "dm" else "未识别"}')

    if category == 'unknown':
        raise ValueError(
            f'无法从文件名识别铁件大类。\n'
            f'文件名需包含"背楞"（如：墙背楞生产清单）或"铁件吊模"（如：铁件吊模打包单）。\n'
            f'当前文件名：{filename}'
        )

    # ---- 2. 背楞：识别部位 ----
    position = ''
    staircase_label = ''
    if category == 'bl':
        position = detect_bl_position(filename)
        if position == '楼梯':
            staircase_label = detect_bl_staircase_label(filename)
        logs.append(
            f'📍 识别部位：{position}'
            f'{"（" + staircase_label + "）" if staircase_label else ""}'
        )
        if position == 'unknown':
            raise ValueError(
                f'无法从文件名识别背楞部位。\n'
                f'文件名需包含部位名称，如：墙、K板、梁、楼梯、节点、阵。\n'
                f'当前文件名：{filename}'
            )

    # ---- 3. 复制文件到输出目录 ----
    suffix = Path(input_path).suffix  # .xlsx 或 .xls
    out_name = f'{filename}_排单.xlsx'
    output_path = str(Path(output_dir) / out_name)
    shutil.copy2(input_path, output_path)

    # ---- 4. 打开副本 ----
    wb = load_workbook(output_path)
    ws = wb.active

    # ---- 5. 查找关键列（在第9行表头中搜索）----
    zone_col = _find_zone_col(ws) if category == 'bl' else None
    spec_col = _find_spec_col(ws)
    bl_name_col = _find_bl_name_col(ws) if category == 'bl' else None

    if zone_col:
        logs.append(f'🔍 背楞区号列：{get_column_letter(zone_col)}列（第{zone_col}列）')
    if spec_col:
        logs.append(f'🔍 规格列：{get_column_letter(spec_col)}列（第{spec_col}列）')
    if bl_name_col:
        logs.append(f'🔍 背楞名称列：{get_column_letter(bl_name_col)}列（第{bl_name_col}列）')

    # ---- 6. 读取所有数据行（区分有效/无效）----
    all_rows = _read_all_data_rows(ws, bl_name_col)
    valid_rows = [r for r in all_rows if r['valid']]
    invalid_rows = [r for r in all_rows if not r['valid']]

    logs.append(f'📊 读取数据行：{len(all_rows)} 行（有效 {len(valid_rows)} 行，无效 {len(invalid_rows)} 行）')

    if not valid_rows:
        wb.close()
        raise ValueError('未在第10行及以后找到有效数据行（B列"背楞名称"无内容），请检查文件内容。')

    # ---- 7. 排序 + 分配排单标识（仅有效行参与）----
    if category == 'bl':
        sorted_rows, sub_logs = _build_sorted_rows_bl(
            valid_rows, position, staircase_label,
            zone_col, spec_col, bl_name_col
        )
    else:
        sorted_rows, sub_logs = _build_sorted_rows_dm(valid_rows, spec_col)

    logs.extend(sub_logs)

    # ---- 8. 在第9行末尾添加"排单标识"列头 ----
    # 找到第9行最后一个非空列
    last_col = 1
    for c in range(ws.max_column, 0, -1):
        val = ws.cell(row=HEADER_ROW, column=c).value
        if val is not None and str(val).strip() not in ('', 'None'):
            last_col = c
            break
    label_col = last_col + 1
    # 确保插入位置不是合并从属格
    while _is_merged_slave(ws, HEADER_ROW, label_col):
        label_col += 1
    ws.cell(row=HEADER_ROW, column=label_col).value = '排单标识'

    logs.append(f'➕ 排单标识列：{get_column_letter(label_col)}列（第{label_col}列）')

    # ---- 9. 清空原数据区 ----
    _clear_data_area(ws, len(all_rows) + 5)  # 多清几行防残留

    # ---- 10. 写回数据 ----
    # 有效行：按排序顺序写，填排单标识
    for i, (row_dict, identifier) in enumerate(sorted_rows):
        target_row = DATA_START_ROW + i
        _write_row(ws, target_row, row_dict['cells'], label_col, identifier)

    # 无效行：按原顺序接在后面，不填标识
    for i, row_dict in enumerate(invalid_rows):
        target_row = DATA_START_ROW + len(sorted_rows) + i
        _write_row(ws, target_row, row_dict['cells'], label_col, None)

    logs.append(f'✏️ 已写回 {len(sorted_rows)} 行有效数据（含排单标识） + {len(invalid_rows)} 行无效数据（不填标识）')

    # ---- 11. 保存 ----
    wb.save(output_path)
    wb.close()
    logs.append(f'💾 已保存：{out_name}')

    return output_path, logs
