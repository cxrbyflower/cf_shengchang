"""
数据清洗、分组、排序、最大包件数截断逻辑
"""
import math
import re
import sys
import pandas as pd
from .classifier import get_category, judge_shape, get_cutting_size, get_sub_group
from .max_qty_db import get_max_qty_from_db, import_from_excel

# Windows 编码兼容：禁用所有 print 输出
def _safe_print(msg):
    """安全打印，避免 Windows 编码问题"""
    pass  # 完全禁用

print = _safe_print


# ============================================================
# 1. 最大包件数查询
# ============================================================

# 缓存已导入标志
_db_initialized = False

def _ensure_db_initialized():
    """确保数据库已初始化并导入数据"""
    global _db_initialized
    if not _db_initialized:
        import_from_excel()
        _db_initialized = True


def get_max_qty(spec: str, width, length=None) -> int:
    """
    查询某规格+宽度的最大包件数
    宽度以生产单中的"宽度"列为准（实际宽度）
    如果同一规格有多条匹配取最严格（最小值）
    
    【核心原则】隔离性设置优先于最大包件数拆分算法
    - 被隔离的规格单独成组，不参与跨规格的最大包件数合并
    - 非隔离组（如 B、BS、BD 混装组）才适用"多规格取最小最大包件数"规则
    
    现在通过SQLite数据库查询最大包件数规则
    """
    _ensure_db_initialized()
    return get_max_qty_from_db(spec, width, length)


# ============================================================
# 2. 读取生产单 Excel
# ============================================================

COL_NAMES = ['序号', '类型', '模板编号', '宽度', '规格', '长度',
             '异形标志', '单件面积', '数量', '面积', '加工图号']


def read_production_order(filepath: str, sheet_name=0) -> pd.DataFrame:
    """
    读取生产单 Excel，返回清洗后的 DataFrame
    支持有表头的情况（自动识别数据起始行）
    """
    # 尝试以无表头方式读取，找到数据起始行
    raw = pd.read_excel(filepath, sheet_name=sheet_name, header=None, dtype=str)

    # 找到第一行：序号列是纯数字"1"的行
    data_start = None
    for idx, row in raw.iterrows():
        first_cell = str(row.iloc[0]).strip()
        if first_cell == '1' or re.match(r'^\s*1\s*$', first_cell):
            data_start = idx
            break

    if data_start is None:
        # 尝试用 header=0 方式
        df = pd.read_excel(filepath, sheet_name=sheet_name, dtype=str)
        # 重命名列
        df = _rename_columns(df)
    else:
        df = raw.iloc[data_start:].reset_index(drop=True)
        df.columns = list(range(len(df.columns)))
        # 只取前11列
        df = df.iloc[:, :11]
        df.columns = COL_NAMES[:len(df.columns)]

    # 清洗空行
    df = df.dropna(how='all')
    # 序号可以是纯数字，也可以包含字母后缀（如 "206L"）
    df = df[df['序号'].astype(str).str.strip().str.match(r'^[A-Za-z0-9]+$')]
    df = df.reset_index(drop=True)

    # 数值列转换
    for col in ['宽度', '长度', '单件面积', '数量', '面积']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    # 字符串列清洗
    for col in ['模板编号', '规格', '异形标志', '加工图号', '类型']:
        if col in df.columns:
            df[col] = df[col].fillna('').astype(str).str.strip()

    # 过滤掉没有模板编号的行（如"合计"行）
    if '模板编号' in df.columns:
        df = df[df['模板编号'].astype(str).str.strip() != '']
        df = df.reset_index(drop=True)

    return df


def _rename_columns(df: pd.DataFrame) -> pd.DataFrame:
    """尝试自动识别并重命名列"""
    col_map = {
        '序号': '序号', '编号': '序号',
        '类型': '类型', '标准': '类型',
        '模板编号': '模板编号', '型号': '模板编号', '规格名称': '模板编号',
        '宽度': '宽度', 'width': '宽度',
        '规格': '规格', '规格代码': '规格',
        '长度': '长度', 'length': '长度',
        '异形标志': '异形标志', '备注': '异形标志',
        '单件面积': '单件面积',
        '数量': '数量', '件数': '数量',
        '面积': '面积', '总面积': '面积',
        '加工图号': '加工图号', '图号': '加工图号',
    }
    new_cols = []
    for c in df.columns:
        c_str = str(c).strip()
        matched = col_map.get(c_str, c_str)
        new_cols.append(matched)
    df.columns = new_cols
    return df


# ============================================================
# 3. 数据处理：判定 + 分组 + 排序 + 截断
# ============================================================

# 分组键：(大类, 形类)
def _get_group_key(row: dict) -> tuple:
    spec = str(row.get('规格', '')).strip().upper()
    shape = row.get('_shape', '异形')
    category = get_category(spec)
    return (category, shape)


def process_data(df: pd.DataFrame, is_hk_project: bool = False) -> pd.DataFrame:
    """
    完整数据处理流水线：
    1. 判定大类
    2. 判定标准/异形
    3. 计算开料尺寸
    4. 预聚合方括号/"斜"/"筋"内容数量（用于分组阈值判断）
    5. 添加分组键

    is_hk_project:
        是否为香港项目。香港项目下 WR 规格单独分组，不受 WR/K 规则影响。
    """
    records = df.to_dict('records')

    # ---- 第一遍：判定大类、形类，提取方括号内容 ----
    for r in records:
        spec = str(r.get('规格', '')).strip().upper()
        category = get_category(spec)
        shape = judge_shape(r)
        cutting = get_cutting_size(r, shape)
        r['_category'] = category
        r['_shape'] = shape
        r['_cutting'] = cutting

    # ---- 预聚合：统计 (category, shape, bracket_content) 的数量总和 ----
    # 只统计 XC/YC 和 加工图号A 规则都未命中的行，与 get_sub_group 优先级对齐
    BRACKET_QTY_THRESHOLD = 3
    bracket_qty_map: dict = {}   # key=(category, shape, bracket_content), value=累计数量

    _bracket_re = re.compile(r'\[([\u4e00-\u9fa5\uff01-\uff5e\w\s]+)\]')

    for r in records:
        template_no = str(r.get('模板编号', '')).strip()
        template_no_upper = template_no.upper()
        drawing_no_upper = str(r.get('加工图号', '')).strip().upper()

        # 与 get_sub_group 保持相同的短路优先级
        if 'A' in drawing_no_upper:
            continue  # 已被 drawing_a 规则捕获，不计入方括号统计
        if 'XC' in template_no_upper or 'YC' in template_no_upper:
            continue  # 已被 xc_yc 规则捕获

        m = _bracket_re.search(template_no)
        if m:
            bracket_content = m.group(1).strip()
            cat = r['_category']
            shp = r['_shape']
            qty_val = r.get('数量', 0)
            try:
                qty_val = int(float(qty_val)) if str(qty_val).strip() not in ('', 'nan') else 0
            except (ValueError, TypeError):
                qty_val = 0
            key = (cat, shp, bracket_content)
            bracket_qty_map[key] = bracket_qty_map.get(key, 0) + qty_val

    # ---- 预聚合：统计 (category, shape) 下含"斜"行的数量总和 ----
    # 只排除已被更高优先级（drawing_a / xc_yc）规则捕获的行
    # 注意：含方括号的行也参与统计，因为同一行可能同时含方括号和"斜"
    XIE_QTY_THRESHOLD = 3
    xie_qty_map: dict = {}   # key=(category, shape), value=含"斜"行的累计数量

    for r in records:
        template_no = str(r.get('模板编号', '')).strip()
        template_no_upper = template_no.upper()
        drawing_no_upper = str(r.get('加工图号', '')).strip().upper()

        # 已被更高优先级规则（drawing_a / xc_yc）捕获的行，不计入"斜"统计
        if 'A' in drawing_no_upper:
            continue
        if 'XC' in template_no_upper or 'YC' in template_no_upper:
            continue

        if '斜' in template_no:
            cat = r['_category']
            shp = r['_shape']
            qty_val = r.get('数量', 0)
            try:
                qty_val = int(float(qty_val)) if str(qty_val).strip() not in ('', 'nan') else 0
            except (ValueError, TypeError):
                qty_val = 0
            key = (cat, shp)
            xie_qty_map[key] = xie_qty_map.get(key, 0) + qty_val

    # ---- 预聚合：统计 (category, shape) 下含"筋"行的数量总和 ----
    # 只排除已被更高优先级（drawing_a / xc_yc / "斜"规则已命中）的行
    JIN_QTY_THRESHOLD = 3
    jin_qty_map: dict = {}   # key=(category, shape), value=含"筋"行的累计数量

    for r in records:
        template_no = str(r.get('模板编号', '')).strip()
        template_no_upper = template_no.upper()
        drawing_no_upper = str(r.get('加工图号', '')).strip().upper()

        # 已被更高优先级规则捕获的行，不计入"筋"统计
        if 'A' in drawing_no_upper:
            continue
        if 'XC' in template_no_upper or 'YC' in template_no_upper:
            continue
        if '斜' in template_no:
            continue

        if '筋' in template_no:
            cat = r['_category']
            shp = r['_shape']
            qty_val = r.get('数量', 0)
            try:
                qty_val = int(float(qty_val)) if str(qty_val).strip() not in ('', 'nan') else 0
            except (ValueError, TypeError):
                qty_val = 0
            key = (cat, shp)
            jin_qty_map[key] = jin_qty_map.get(key, 0) + qty_val

    # ---- 第二遍：根据聚合结果分配分组键 ----
    processed = []
    for r in records:
        spec = str(r.get('规格', '')).strip().upper()
        category = r['_category']
        shape = r['_shape']
        template_no = str(r.get('模板编号', '')).strip()
        template_no_upper = template_no.upper()
        drawing_no_upper = str(r.get('加工图号', '')).strip().upper()

        # 判断该行的方括号内容是否超过阈值
        bracket_over = True  # 默认触发独立分组（兜底安全）
        if 'A' not in drawing_no_upper and 'XC' not in template_no_upper and 'YC' not in template_no_upper:
            m = _bracket_re.search(template_no)
            if m:
                bracket_content = m.group(1).strip()
                total_qty = bracket_qty_map.get((category, shape, bracket_content), 0)
                bracket_over = (total_qty > BRACKET_QTY_THRESHOLD)

        # 判断该行含"斜"时，同大类同形类下含"斜"行数量总和是否超过阈值
        xie_over = True  # 默认触发独立分组（兜底安全）
        if 'A' not in drawing_no_upper and 'XC' not in template_no_upper and 'YC' not in template_no_upper:
            if '斜' in template_no:
                total_qty = xie_qty_map.get((category, shape), 0)
                xie_over = (total_qty > XIE_QTY_THRESHOLD)

        # 判断该行含"筋"时，同大类同形类下含"筋"行数量总和是否超过阈值
        jin_over = True  # 默认触发独立分组（兜底安全）
        if 'A' not in drawing_no_upper and 'XC' not in template_no_upper and 'YC' not in template_no_upper and '斜' not in template_no:
            if '筋' in template_no:
                total_qty = jin_qty_map.get((category, shape), 0)
                jin_over = (total_qty > JIN_QTY_THRESHOLD)

        drawing_no = str(r.get('加工图号', '')).strip()
        r['_sub_group'] = get_sub_group(
            spec, shape, category, template_no, drawing_no,
            bracket_qty_over_threshold=bracket_over,
            xie_qty_over_threshold=xie_over,
            jin_qty_over_threshold=jin_over,
            is_hk_project=is_hk_project,
        )
        r['_group_key'] = r['_sub_group']
        processed.append(r)

    result_df = pd.DataFrame(processed)
    return result_df


def sort_and_split_groups(df: pd.DataFrame) -> dict:
    """
    按分组键分组，每组内按规则排序，按最大包件数截断，
    返回 {group_key: [DataFrame of items]}
    每个列表项是一个"物流卡数据包"（一个sheet的数据）
    
    【核心原则】隔离性设置优先于最大包件数拆分算法
    - 被隔离的规格（如BP、GY、DB、DP、EB、MB等）单独成组，不参与跨规格的最大包件数合并
    - 非隔离组（如B、BS、BD混装）才适用"多规格取最小最大包件数"规则
    
    特殊规则：
    - DP/EB/MB：单独放在一张物流卡，数量求和超过60则拆分到另一张卡
    - EC 大类：如果标准形 + 异形总数 ≤ 300，合并放在同一张物流卡
    - R角 大类：如果标准形 + 异形总数 ≤ 300，合并放在同一张物流卡
    """
    # 先按原始分组键分组
    raw_groups = {}
    for group_key, group_df in df.groupby('_group_key'):
        raw_groups[group_key] = group_df
    
    # 处理 EC 和 R 角的合并逻辑
    merged_groups = _merge_ec_r_groups(raw_groups)
    
    groups = {}
    for group_key, group_df in merged_groups.items():
        # 保存原始索引
        group_df = group_df.copy()
        group_df['_original_index'] = group_df.index
        
        # 排序规则：先按规格 -> 再按宽度 -> 长度
        sort_cols = []
        
        # YC组优先按加工图号排序
        if '_yc_' in group_key and '加工图号' in group_df.columns:
            sort_cols.append('加工图号')
        
        if '规格' in group_df.columns:
            sort_cols.append('规格')
        if '宽度' in group_df.columns:
            sort_cols.append('宽度')
        if '长度' in group_df.columns:
            sort_cols.append('长度')
        if sort_cols:
            group_df = group_df.sort_values(sort_cols).reset_index(drop=True)

        # 判断是否为隔离组（隔离组不参与跨规格的最大包件数合并）
        # 注意：60限制规则已简化，只保留动态条件（多规格混装/单规格多宽度）
        # 以下隔离组已取消隔离特性：
        # - P板：GY/DB/TBEC/TBYC/BP/BD/KA/WA/BA/WRA
        # - 阴角：SC/SCE/YC
        # - 60限制：全部取消，按正常规格规则处理
        is_isolated = any(isolated_marker in group_key for isolated_marker in 
                         ['_sp_spe', '_cj', '_bb_lock',  # 保留：阴角SP/SPE/CJ，配件BB锁
                          '_accessories_dp', '_accessories_eb', '_accessories_mb'])  # 保留：配件DP/EB/MB
        
        # 方括号组不再强制限制60，按正常规则处理
        is_bracket_group = False
        
        # 按最大包件数截断（针对每行数量）
        chunks = _split_by_max_qty(group_df, is_isolated_group=is_isolated, 
                                   is_bracket_group=is_bracket_group)
        groups[group_key] = chunks

    return groups


def _merge_ec_r_groups(raw_groups: dict) -> dict:
    """
    对 EC 大类，如果标准形 + 异形总数 ≤ 300，则合并分组放在同一张物流卡中
    """
    # 找出 EC 的分组
    ec_groups = {}   # {sub_category: {'标准': df, '异形': df}}
    other_groups = {}
    
    for group_key, group_df in raw_groups.items():
        parts = group_key.rsplit('___', 1)
        sub_category = parts[0]
        shape = parts[1] if len(parts) > 1 else '异形'
        
        if sub_category == 'ec':
            if 'ec' not in ec_groups:
                ec_groups['ec'] = {}
            ec_groups['ec'][shape] = group_df
        else:
            other_groups[group_key] = group_df
    
    result = dict(other_groups)
    
    # 处理 EC 合并
    for sub_category, shape_dict in ec_groups.items():
        total_qty = 0
        for shape, df in shape_dict.items():
            qty = df['数量'].sum() if '数量' in df.columns else len(df)
            total_qty += qty
        
        if total_qty <= 300 and len(shape_dict) > 1:
            # 合并标准形和异形
            merged_df = pd.concat(shape_dict.values(), ignore_index=True)
            result[f'{sub_category}___合并'] = merged_df
        else:
            # 不合并，保持原样
            for shape, df in shape_dict.items():
                result[f'{sub_category}___{shape}'] = df
    
    return result


def _get_accum_key(spec: str, width) -> tuple:
    """
    获取用于累计数量的key（用于最大包件数限制）
    
    规则（不分宽度不分长度）：
    - 不限制（99999）: BB条, SP, SPE, GY, DB, TBEC, TBYC
    - DP/EB/MB 单独成卡：
      - 单规格单宽度 → 按各自规格的正常限制值（DP不限量，EB/MB按规格限制）
      - 单规格多宽度 → 限制60
    - 限制70（独立）: CJ, CJV
    - 限制100（通用混装组）: IC, ICA, ICV, SL, SLV, BV, WEC, WREC, ICV, K, W, WR, D, B, BS 等
      → 共享key ('GENERAL_MIXED_GROUP',)，混装总数不超过100
    - 限制300（独立）: EC, R
    - 其他规格：按各自正常规则处理
    
    【60限制规则已简化】只保留以下动态条件：
    - 多规格混装（≥2个规格）→ 限制60
    - 单规格但多宽度 → 限制60
    """
    spec_up = str(spec).strip().upper()
    
    # 1. 不限量组（99999）：BB条, DB, GY, SP, SPE, TBEC, TBYC
    # 不分宽度和长度，不拆分，有多少放多少，不受数量限制
    NO_LIMIT_SPECS = {'BB条', 'DB', 'GY', 'SP', 'SPE', 'TBEC', 'TBYC'}
    if spec_up in NO_LIMIT_SPECS:
        return ('NO_LIMIT', spec_up)  # 每个规格独立，但都不限制
    
    # 2. DP/EB/MB 单独成卡：各自独立的key，但限制值由_split_by_max_qty动态决定
    # - 单规格单宽度 → 按各自规格的正常限制值
    # - 单规格多宽度 → 限制60
    if spec_up in ('DP', 'EB', 'MB'):
        return (f'ACCESSORY_{spec_up}',)  # DP、EB、MB各自独立成卡
    
    # 3. 限制70（独立）：CJ, CJV
    if spec_up in ('CJ', 'CJV'):
        return (spec_up,)  # 各自独立，累计限制70
    
    # 4. 独立规格（限制300）
    if spec_up in ('EC', 'R'):
        return (spec_up,)  # 各自独立，累计限制300
    
    # 7. 通用混装组（限制100）
    # 包括：IC, ICA, ICV, SL, SLV, BV, WEC, WREC, K, W, WR, D, B, BS 等
    # 这些规格混装时共享同一个key，总数不超过100
    return ('GENERAL_MIXED_GROUP',)


def _get_max_qty_for_key(accum_key: tuple, spec: str, width, length=None) -> int:
    """
    获取指定 accum_key 的最大包件数限制

    【规则】单个规格在同大类同形类的一张物流卡中的最大包件数：
    - CJ、CJV → 70（不分宽度和长度）
    - BV、BA、IC、SL、SLV、WEC、WREC、ICV、K → 100（不分宽度和长度）
    - BP、BP2 → 260（不分宽度和长度）
    - EB、MB、EC、R → 300（不分宽度和长度）
    - DP → 不限量（99999），单规格多宽度时由_split_by_max_qty动态限制60
    - W、WR、D、B、BS、BD → 按宽度区间：
        * 50-250 → 100
        * 300-350 → 84
        * 400-450 → 64
        * 500-600 → 40
    - 其他规格：按正常规则处理
    
    【60限制规则已简化】只保留以下动态条件：
    - 多规格混装（≥2个规格）→ 限制60
    - 单规格但多宽度 → 限制60
    """
    key = accum_key[0]
    spec_up = str(spec).strip().upper()

    # 1. 不限制组（99999）
    if key == 'NO_LIMIT':
        return 99999

    # 2. 配件隔离组（DP/EB/MB）：返回默认值，由_split_by_max_qty动态决定
    # - DP → 默认不限量99999（单规格单宽度时），单规格多宽度时由_calc_limit返回60
    # - EB → 默认不限量99999（单规格单宽度时），单规格多宽度时由_calc_limit返回60
    # - MB → 默认不限量99999（单规格单宽度时），单规格多宽度时由_calc_limit返回60
    if key.startswith('ACCESSORY_'):
        return 99999  # 默认不限量，实际限制由_split_by_max_qty中的_calc_limit动态决定

    # 3. 限制70（独立）：CJ, CJV
    if spec_up in ('CJ', 'CJV'):
        return 70

    # 4. 限制100（不分宽度和长度）：BV, BA, IC, SL, SLV, WEC, WREC, ICV, K
    LIMIT_100_SPECS = {'BV', 'BA', 'IC', 'SL', 'SLV', 'WEC', 'WREC', 'ICV', 'K'}
    if spec_up in LIMIT_100_SPECS:
        return 100

    # 5. BP、BP2 限制260（不分宽度和长度）
    if spec_up in ('BP', 'BP2'):
        return 260

    # 6. EC、R 限制300（不分宽度和长度）
    if spec_up in ('EC', 'R'):
        return 300

    # 【重要】W系列规格优先匹配宽度区间限制，必须放在其他判断之前
    # 9. W、WR、D、B、BS、BD 按宽度区间限制
    W_SERIES_SPECS = {'W', 'WR', 'D', 'B', 'BS', 'BD'}
    if spec_up in W_SERIES_SPECS:
        # 获取宽度值（强制转换）
        try:
            width_str = str(width).strip() if width is not None else ''
            width_val = int(float(width_str)) if width_str and width_str not in ('', 'nan', 'None', '0') else 0
        except (ValueError, TypeError):
            width_val = 0
        
        # 强制按宽度区间返回限制值
        if 50 <= width_val <= 250:
            return 100
        elif 300 <= width_val <= 350:
            return 84
        elif 400 <= width_val <= 450:
            return 64
        elif 500 <= width_val <= 600:
            return 40
        else:
            # 超出所有已知范围，按默认100处理
            return 100

    # 10. 通用混装组：先查数据库获取按宽度的限制，查不到再回退到100
    if key == 'GENERAL_MIXED_GROUP':
        db_max_qty = get_max_qty(spec, width, length)
        if db_max_qty < 99999:
            return db_max_qty
        return 100

    # 11. 其他：查询数据库
    return get_max_qty(spec, width, length)


def _split_by_max_qty(df: pd.DataFrame, is_isolated_group: bool = False, 
                      is_bracket_group: bool = False) -> list:
    """
    对分组内数据按最大包件数进行截断拆分

    【核心原则】
    1. 同规格同宽度优先拆分：按该规格-宽度的最大限制值拆分
    2. 不刻意凑60：单规格多宽度的卡自然合并，超限就拆分
    3. 多规格混装走60限制

    【拆分策略】
    - 第一步：按规格-宽度组合拆分，每组按其最大限制值拆分
    - 第二步：按规格分组合并（同一规格尽量放一起）
    - 第三步：超限拆分，不刻意凑60

    参数:
        df: 分组数据（已按规格->宽度->长度排序）
        is_isolated_group: 是否为隔离组
        is_bracket_group: 是否为方括号隔离组（已取消强制限制）

    返回每个 sheet 的 DataFrame 列表
    """
    if df.empty:
        return [pd.DataFrame()]

    # 内部临时字段（输出时清理）
    INTERNAL_FIELDS_TO_REMOVE = ('_max_qty', '_accum_key', '_qty', '_spec', '_width', '_category', '_sub_group', '_group_key')

    def _clean_rows(rows):
        return [
            {k: v for k, v in r.items() if k not in INTERNAL_FIELDS_TO_REMOVE}
            for r in rows
        ]

    # 辅助函数：判断是否为单规格多宽度或多规格混装
    def _is_multi_width_or_multi_spec(remaining_rows):
        """判断是否多规格混装或单规格多宽度"""
        if not remaining_rows:
            return False
        specs_widths = {}
        for r in remaining_rows:
            spec = str(r.get('规格', '')).strip().upper()
            width = r.get('宽度', 0)
            try:
                width = int(float(width)) if str(width).strip() not in ('', 'nan') else 0
            except (ValueError, TypeError):
                width = 0
            if spec not in specs_widths:
                specs_widths[spec] = set()
            if width > 0:
                specs_widths[spec].add(width)
        # 多规格混装
        if len(specs_widths) >= 2:
            return True
        # 单规格多宽度
        for spec, widths in specs_widths.items():
            if len(widths) >= 2:
                return True
        return False

    # 辅助函数：计算当前卡片的限制值
    def _calc_limit_for_card(remaining_rows, current_spec=None):
        """
        计算当前卡片的限制值：
        1. 多规格混装 → 限制60
        2. 单规格多宽度 → 限制60
        3. 单规格单宽度 → 按该规格-宽度的正常限制值
        """
        if not remaining_rows:
            return 99999
        
        # 获取唯一的规格-宽度组合
        spec_widths = {}
        for r in remaining_rows:
            spec = str(r.get('规格', '')).strip().upper()
            width = int(float(r.get('宽度', 0))) if str(r.get('宽度', '')).strip() not in ('', 'nan') else 0
            if spec not in spec_widths:
                spec_widths[spec] = set()
            if width > 0:
                spec_widths[spec].add(width)
        
        specs = list(spec_widths.keys())
        all_widths = [w for widths in spec_widths.values() for w in widths]
        
        # 多规格混装 → 限制60
        if len(specs) >= 2:
            return 60
        
        # 单规格多宽度 → 限制60
        if len(specs) == 1 and len(all_widths) >= 2:
            return 60
        
        # 单规格单宽度 → 按正常限制值
        if len(specs) == 1 and len(all_widths) == 1:
            spec = specs[0]
            width = list(all_widths)[0]
            accum_key = _get_accum_key(spec, width)
            return _get_max_qty_for_key(accum_key, spec, width)
        
        return 99999

    # ==================== 第一步：按规格-宽度组合拆分 ====================
    # 收集每个规格-宽度组合的数据
    spec_width_chunks = {}  # {(spec, width): [row_dicts]}
    
    for _, row in df.iterrows():
        spec = str(row.get('规格', '')).strip().upper()
        width = row.get('宽度', 0)
        qty = row.get('数量', 0)
        try:
            qty = int(float(qty)) if str(qty).strip() not in ('', 'nan') else 0
        except (ValueError, TypeError):
            qty = 0
        
        accum_key = _get_accum_key(spec, width)
        max_q = _get_max_qty_for_key(accum_key, spec, width)
        
        row_dict = dict(row)
        row_dict['_spec'] = spec
        row_dict['_width'] = int(float(width)) if str(width).strip() not in ('', 'nan') else 0
        row_dict['_max_qty'] = max_q
        row_dict['_accum_key'] = accum_key
        row_dict['_qty'] = qty
        
        key = (spec, row_dict['_width'])
        if key not in spec_width_chunks:
            spec_width_chunks[key] = []
        spec_width_chunks[key].append(row_dict)

    # 对每个规格-宽度组合按其最大限制值拆分
    # 每个"块"是一个 (spec, width, qty, rows) 的元组
    all_chunks = []  # [(spec, width, chunk_qty, rows)]
    
    for (spec, width), rows in sorted(spec_width_chunks.items()):
        # 获取该规格-宽度的最大限制值
        max_q = rows[0]['_max_qty'] if rows else 99999
        
        if max_q >= 99999:
            # 不限量，全部作为一个块
            all_chunks.append((spec, width, sum(r['_qty'] for r in rows), rows))
        else:
            # 按最大限制值拆分
            remaining_rows = list(rows)
            while remaining_rows:
                current_total = 0
                current_chunk_rows = []
                for r in remaining_rows:
                    if current_total + r['_qty'] <= max_q:
                        current_chunk_rows.append(r)
                        current_total += r['_qty']
                    else:
                        break
                
                if not current_chunk_rows:
                    # 剩余行单个就超过限制，强制处理
                    current_chunk_rows = [remaining_rows[0]]
                    current_total = remaining_rows[0]['_qty']
                
                # 从remaining_rows中移除已处理的
                for r in current_chunk_rows:
                    remaining_rows.remove(r)
                
                all_chunks.append((spec, width, current_total, current_chunk_rows))
    
    # ==================== 第二步：按规格分组合并 ====================
    # 按规格排序，规格相同的按宽度排序
    all_chunks.sort(key=lambda x: (x[0], x[1]))  # (spec, width)
    
    # ==================== 第三步：生成物流卡 ====================
    sheets = []
    current_sheet_rows = []
    current_sheet_total = 0
    current_sheet_specs = set()  # 当前卡片中的规格集合
    current_sheet_widths = set()  # 当前卡片中的宽度集合
    
    for spec, width, chunk_qty, chunk_rows in all_chunks:
        chunk_total_qty = sum(r['_qty'] for r in chunk_rows)
        
        # 计算当前规格-宽度的限制值
        chunk_max_q = chunk_rows[0]['_max_qty'] if chunk_rows else 99999
        
        # 计算如果把这个块加入当前卡片后的限制值
        test_rows = current_sheet_rows + chunk_rows
        new_limit = _calc_limit_for_card(test_rows)
        
        # 检查是否能放入当前卡片
        can_fit_in_current = (current_sheet_total + chunk_total_qty <= new_limit)
        
        if can_fit_in_current:
            # 可以放入当前卡片
            current_sheet_rows.extend(chunk_rows)
            current_sheet_total += chunk_total_qty
            current_sheet_specs.add(spec)
            current_sheet_widths.add(width)
        else:
            # 不能放入，保存当前卡片，开启新卡片
            if current_sheet_rows:
                sheets.append(pd.DataFrame(_clean_rows(current_sheet_rows)).reset_index(drop=True))
            
            # 新卡片从这个块开始
            current_sheet_rows = list(chunk_rows)
            current_sheet_total = chunk_total_qty
            current_sheet_specs = {spec}
            current_sheet_widths = {width}
    
    # 保存最后一个卡片
    if current_sheet_rows:
        sheets.append(pd.DataFrame(_clean_rows(current_sheet_rows)).reset_index(drop=True))
    
    if not sheets:
        sheets = [pd.DataFrame()]
    
    return sheets


# ============================================================
# 4. 计算编号和份数
# ============================================================

def build_sheet_metadata(all_sheets_by_group: dict, generation_count: int = 1) -> list:
    """
    计算每个 sheet 的编号和份数信息
    返回 [{'group_key', 'sheet_df', 'file_idx', 'sheet_idx', 'total_files', 'total_sheets_in_file', 'original_indices'}]
    """
    # 展开所有 sheet
    all_sheets = []
    for group_key, sheet_list in all_sheets_by_group.items():
        for sheet_df in sheet_list:
            # 提取原始索引
            if '_original_index' in sheet_df.columns:
                original_indices = sheet_df['_original_index'].tolist()
            else:
                original_indices = sheet_df.index.tolist()
            all_sheets.append({
                'group_key': group_key,
                'sheet_df': sheet_df,
                'original_indices': original_indices
            })

    total_sheets = len(all_sheets)
    MAX_SHEETS_PER_FILE = 9

    total_files = math.ceil(total_sheets / MAX_SHEETS_PER_FILE) if total_sheets > 0 else 1

    result = []
    for global_idx, item in enumerate(all_sheets):
        file_idx = global_idx // MAX_SHEETS_PER_FILE + 1
        sheet_in_file = global_idx % MAX_SHEETS_PER_FILE + 1

        # 每个文件内的 sheet 总数
        file_start = (file_idx - 1) * MAX_SHEETS_PER_FILE
        file_end = min(file_start + MAX_SHEETS_PER_FILE, total_sheets)
        sheets_in_this_file = file_end - file_start

        result.append({
            'group_key': item['group_key'],
            'sheet_df': item['sheet_df'],
            'file_idx': file_idx,          # 第几个大Excel（物流卡序号）
            'sheet_idx': sheet_in_file,     # 在大Excel中的第几个sheet
            'total_files': total_files,     # 大Excel总数（物流卡总数）
            'total_sheets_in_file': sheets_in_this_file,  # 本文件share总数（份数）
            'generation_count': generation_count,
            # 编号格式: A/B-C
            # A = 当前物流卡序号，B = 物流卡总数，C = 当前sheet序号
            # 例: 1/6-1 → 共6张物流卡，第1张卡里的第1个sheet
            #     1/6-2 → 共6张物流卡，第1张卡里的第2个sheet
            #     2/6-1 → 共6张物流卡，第2张卡里的第1个sheet
            'number_str': f"{file_idx}/{total_files}-{sheet_in_file}",
            # 份数: 本文件内sheet总数
            'copies_str': f"共：{sheets_in_this_file} 份",
        })

    return result
