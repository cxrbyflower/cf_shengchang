"""
大类识别 + 标准形/异形判定引擎
根据用户提供的完整业务规则实现
"""
import re
import pandas as pd


# ============================================================
# 1. 各大类的规格代码映射表
# ============================================================

P_BOARD_SPECS = {
    'D', 'B', 'BS', 'BP', 'BD', 'BDS', 'BEC', 'WEC', 'GB', 'U', 'W', 'WR',
    'WRA', 'WREC', 'K', 'KA', 'BA', 'KS', 'WA', 'T', 'WSE', 'CP', 'CPP',
    'PH', 'SB', 'WXS', 'WX', 'PC', 'WS',
    # P板特殊异形类（直接归P板大类，且为异形）
    'SP', 'SPE', 'SP-IC', 'SP-ICB', 'SP-ICT', 'SP-SC', 'SP-ICX', 'KCE',
    'GY', 'DB', 'TBEC', 'TBYC',
}

YINJIAO_SPECS = {
    'SL', 'SLY', 'SC', 'SCE', 'IC', 'ICV', 'SLP', 'SLYP', 'ICA', 'SLV',
    'CC', 'LS', 'LSC', 'LSCE', 'CJ', 'CJV', 'ICY',
    # SP/SPE/SP-ICB/SP-IC/SP-ICX 属于阴角大类（直接归阴角，且为异形）
    'SP', 'SPE', 'SP-ICB', 'SP-IC', 'SP-ICX',
}

YACAO_SPECS = {'YC', 'YCX', 'YZ', 'SYC'}

YITI_SPECS = {
    'BDS', 'N2', 'N3', 'N5', 'N1', 'N4', 'M1', 'M2', 'M3', 'M4', 'M6',
    'BYZ', 'N2DS', 'N2YZ', 'N3DS', 'N3X', 'N5DS', 'N6', 'N6DS', 'N6X',
    'N7', 'YC3X',
}

EC_SPECS = {'EC', 'ECT', 'ECH', 'ECX', 'ECP'}

R_SPECS = {'R', 'RK'}

ACCESSORIES_SPECS = {
    '150DP', '150龙骨', '19510L', 'BB', 'BKS', 'DP', 'EB', 'MB',
    'BB锁',  # BB锁直接认定为标准形，单独放置
}

# 飞机板规格（P板+EC的组合）
AIRPLANE_SPECS = {'BEC'}

# 规格到大类的映射（优先级从高到低）
CATEGORY_ORDER = [
    'airplane',    # 飞机板（必须在P板之前）
    'yiti',        # 一体型材
    'ec',          # EC大类
    'yinjiao',     # 阴角大类
    'yacao',       # 压槽大类
    'r_angle',     # R角大类
    'accessories', # 配件大类
    'p_board',     # P板大类（最后，兜底）
]


def get_category(spec: str) -> str:
    """
    根据规格代码判断所属大类
    返回: 'p_board'/'yinjiao'/'yacao'/'yiti'/'ec'/'r_angle'/'accessories'/'airplane'/'unknown'
    """
    s = str(spec).strip().upper()

    # 飞机板
    if s in AIRPLANE_SPECS or s == 'BEC':
        return 'airplane'

    # 一体型材（BDS与P板有重叠，一体型材优先）
    if s in YITI_SPECS:
        return 'yiti'

    # EC大类
    if s in EC_SPECS:
        return 'ec'

    # 阴角大类
    if s in YINJIAO_SPECS:
        return 'yinjiao'

    # 压槽大类
    if s in YACAO_SPECS:
        return 'yacao'

    # R角大类
    if s in R_SPECS:
        return 'r_angle'

    # 配件大类
    if s in ACCESSORIES_SPECS:
        return 'accessories'

    # SP-ICB / SP-IC 特殊处理（阴角）
    if s.startswith('SP-IC'):
        return 'yinjiao'

    # SP-SL 特殊处理（阴角）
    if s.startswith('SP-SL') or s == 'SP-SL':
        return 'yinjiao'

    # P板大类（兜底）
    if s in P_BOARD_SPECS:
        return 'p_board'

    return 'p_board'  # 默认归入P板


# ============================================================
# 2. 标准宽度常量
# ============================================================

P_BOARD_STANDARD_WIDTHS = {
    50, 60, 70, 80, 90, 100, 110, 120, 125, 130, 140, 150, 200,
    250, 300, 350, 400, 450, 500, 600,
}

EC_STANDARD_WIDTHS = {40, 50, 55, 65, 75, 85, 95, 105}


# ============================================================
# 3. 判断是否包含异形特殊字符
# ============================================================

def _has_qj_qx(template_no: str) -> bool:
    """含有 QJ- 或 QX- (切角/斜切) -> 特殊异形件"""
    return bool(re.search(r'QJ[-–]|QX[-–]', str(template_no), re.IGNORECASE))


def _has_yx_suffix(template_no: str) -> bool:
    """模板编号是否含 -YX1、-YX2、YX1、YX2 或 YX（不带横线/空格均可）"""
    return bool(re.search(r'(?:-?\s*YX[12]|(?<![A-Z])YX(?![A-Z0-9]))', str(template_no), re.IGNORECASE))


def _has_rl_suffix(template_no: str) -> bool:
    """模板编号后缀是否含 R 或 L（标准形标志）"""
    # 需要精确匹配尾部的 R/L，避免误匹配中间字符
    return bool(re.search(r'\b[RL]\b', str(template_no), re.IGNORECASE))


def _has_k_or_slash(template_no: str) -> bool:
    """含有 K（孔位）或 / (多孔)"""
    return bool(re.search(r'K|/', str(template_no)))


def _strip_brackets(text: str) -> str:
    """去除括号内的内容（用于判断时的清洗，不用于展示）"""
    return re.sub(r'（[^）]*）|\([^)]*\)', '', str(text)).strip()


def _extract_prefix_number(template_no: str) -> int | None:
    """
    从模板编号中提取最前面的数字（整体数值，用于阴角等大类的标准/异形判断）
    例: '1010 SL 400' -> 1010
        '15 IC 200' -> 15
    """
    m = re.match(r'^\s*(\d+)', str(template_no).strip())
    if m:
        return int(m.group(1))
    return None


# ============================================================
# 4. 标准形/异形判定逻辑
# ============================================================

def _is_yx_flag_set(yx_flag: str) -> bool:
    """异形标志是否非空（有效值）"""
    v = str(yx_flag).strip().lower()
    return v not in ('', 'nan', 'none')


def _is_drawing_set(drawing: str) -> bool:
    """加工图号是否非空（有效值）"""
    v = str(drawing).strip().lower()
    return v not in ('', 'nan', 'none')


def judge_shape(row: dict) -> str:
    """
    判断一行数据是"标准"还是"异形"

    三种大类情况：
      情况一：P板大类
      情况二：EC大类
      情况三：阴角/压槽/一体型材/配件/R角大类

    通用判断步骤（情况一/二/三均适用）：
      Step1: 异形标志非空 → 异形
      Step2: 模板编号含 -YX1/-YX2 → 异形
      Step3: 模板编号后缀含 R 或 L → 标准形（仅对排除WA/BA/KA/WRA的P板适用）
      Step4: 按大类规则用宽度/前缀数字判断
    """
    spec = str(row.get('规格', '')).strip().upper()
    template_no_raw = str(row.get('模板编号', '')).strip()
    template_no = _strip_brackets(template_no_raw)  # 清洗括号，仅用于判断
    yx_flag = str(row.get('异形标志', '')).strip()
    drawing = str(row.get('加工图号', '')).strip()
    width_raw = row.get('宽度', '')

    # 读取生产单"宽度"列（P板/EC 直接用，第三类作为实际宽度）
    try:
        width = int(float(str(width_raw).strip())) if str(width_raw).strip() not in ('', 'nan', 'None') else None
    except (ValueError, TypeError):
        width = None

    category = get_category(spec)

    # ---- 飞机板特殊处理（不走通用流程）----
    if category == 'airplane':
        if width in (100, 200):
            return '标准'
        return '异形'

    # ---- P板特殊类型：GY/DB/TBEC/TBYC → 直接异形（不走通用流程）----
    if spec in ('GY', 'DB', 'TBEC', 'TBYC'):
        return '异形'

    # ---- CLK, BV 直接判断为异形 ----
    if spec in ('CLK', 'BV'):
        return '异形'

    # ---- P板大类：模板编号含"切斜"/"斜"/"切" → 直接异形 ----
    if category == 'p_board':
        if any(keyword in template_no for keyword in ('切斜', '斜', '切')):
            return '异形'

    # ---- P板特殊类型：SP/SPE/SP-IC/SP-ICB/SP-ICT/SP-SC/SP-ICX/WSE/KCE —— 后缀无YX1/YX2/YX → 直接异形 ----
    P_BOARD_YX_SPECS = {'SP', 'SPE', 'SP-IC', 'SP-ICB', 'SP-ICT', 'SP-SC', 'SP-ICX', 'WSE', 'KCE'}
    if spec in P_BOARD_YX_SPECS:
        # 检查模板编号是否不含 YX1/YX2/YX 后缀
        if not _has_yx_suffix(template_no):
            return '异形'

    # ---- 阴角特殊类型：SP/SPE/SP-ICB/SP-IC/SP-ICX → 直接异形（不走通用流程）----
    if spec in ('SP', 'SPE', 'SP-ICB', 'SP-IC', 'SP-ICX'):
        return '异形'

    # ---- 阴角特殊类型：ICY/SLY/SLYP/SC/SCE/CJ/SP-ICX → 直接异形 ----
    # 无论模板编号后缀是否含 YX/YX1/YX2，均判定为异形
    # 注意：CJV, IC 走通用子串匹配规则，不在此列表中
    YINJIAO_DIRECT_YX_SPECS = {'ICY', 'SLY', 'SLYP', 'SC', 'SCE', 'CJ', 'SP-ICX'}
    if spec in YINJIAO_DIRECT_YX_SPECS:
        return '异形'

    # ============================================================
    # 通用判断流程
    # ============================================================

    # Step1: 异形标志非空 → 异形
    if _is_yx_flag_set(yx_flag):
        return '异形'

    # Step2: 模板编号含 -YX1 或 -YX2 → 异形
    if _has_yx_suffix(template_no):
        return '异形'

    # Step3: 按大类规则继续判断
    # 情况一：P板 —— 直接用"宽度"列
    if category == 'p_board':
        return _judge_p_board(spec, template_no, width, template_no_raw)

    # 情况二：EC —— 直接用"宽度"列
    elif category == 'ec':
        return _judge_ec(spec, template_no, width)

    # 情况三：阴角/压槽/一体型材/配件/R角 —— 用模板编号前缀数字作为"逻辑宽度"判断
    elif category == 'yinjiao':
        prefix = _extract_prefix_number(template_no)
        return _judge_yinjiao_by_prefix(spec, template_no, prefix)

    elif category == 'yacao':
        prefix = _extract_prefix_number(template_no)
        return _judge_yacao_by_prefix(template_no, prefix)

    elif category == 'yiti':
        prefix = _extract_prefix_number(template_no)
        return _judge_yiti_by_prefix(template_no, prefix)

    elif category == 'r_angle':
        prefix = _extract_prefix_number(template_no)
        return _judge_r_angle_by_prefix(template_no, prefix, width)

    elif category == 'accessories':
        # BB锁 直接认定为标准形
        if spec == 'BB锁':
            return '标准'
        prefix = _extract_prefix_number(template_no)
        return _judge_accessories_by_prefix(template_no, prefix)

    return '异形'


# ---- P板判断（情况一：直接用"宽度"列） ----
def _judge_p_board(spec, template_no, width, template_no_raw):
    s = spec.upper()

    # ---- KA/WA/BA/WRA 优先判断：仅 宽度200 且 含 DX 或 SX -> 标准，其余一律异形 ----
    # 注意：KA/WA/BA/WRA 即使含 D1/D2/D3 或 90JTB，也不享受标准待遇，必须走自己的规则
    if s in ('KA', 'WA', 'BA', 'WRA'):
        if width == 200 and re.search(r'\b(SX|DX)\b', template_no, re.IGNORECASE):
            return '标准'
        return '异形'

    # ---- 其余P板规格（非KA/WA/BA/WRA）：D1/D2/D3 -> 标准 ----
    if re.search(r'\bD[123]\b', template_no, re.IGNORECASE):
        return '标准'

    # ---- 其余P板规格：90JTB -> 标准 ----
    if '90JTB' in template_no.upper():
        return '标准'

    # ---- 其余P板规格：宽度在标准列表中 -> 标准 ----
    if width in P_BOARD_STANDARD_WIDTHS:
        return '标准'

    return '异形'


# ---- EC判断（情况二：直接用"宽度"列） ----
def _judge_ec(spec, template_no, width):
    # 优先检查模板编号是否包含标准EC规格字样
    ec_standard_patterns = [
        r'^105\s*EC',          # 105 EC
        r'^40\s*R',            # 40 R
        r'^50\s*R',            # 50 R
        r'^55\s*EC',           # 55 EC
        r'^65\s*ECP?',         # 65 EC / 65 ECP
        r'^75\s*EC',           # 75 EC
        r'^85\s*(EC|R)',       # 85 EC / 85 R
        r'^95\s*EC',           # 95 EC
        r'^EC\b',              # 纯 EC 开头（如 EC 100）
    ]
    for pat in ec_standard_patterns:
        if re.search(pat, template_no.strip(), re.IGNORECASE):
            return '标准'

    # 其次看宽度是否在 EC 标准宽度集合内
    if width in EC_STANDARD_WIDTHS:
        return '标准'

    return '异形'


# ============================================================
# 情况三：阴角/压槽/一体型材/配件/R角
# 用模板编号前缀数字作为"逻辑宽度"匹配标准规则
# 注意：前缀数字仅用于判断标准/异形，不代表实际宽度
# ============================================================

# ---- 阴角判断 ----

# 阴角通用规格（排除 ICV/SLV）适用的标准形前缀集合
# 规则：模板编号前缀数字等于以下任意一个，即为标准形
YINJIAO_STANDARD_PREFIXES = {
    15, 1014, 1010, 1011, 10115, 11510,
    1012, 1210, 10125, 12510, 10165, 16510,
    10175, 17510, 1020, 2010, 1510, 1015,
    1511, 1115, 15115, 11515, 1512, 1215,
    1513, 1315, 1514, 1415, 1515,
    1516, 1615, 1517, 1715, 1518, 1815,
    1519, 1915, 1013, 1310, 1410,
    15125, 12515,
}

# ICV/SLV 专用规格集合（SL 已移除，走通用规则）
YINJIAO_ICV_SLV_SPECS = {'ICV', 'SLV'}


def _judge_yinjiao_icv_slv(template_no, prefix):
    """
    ICV / SLV 专用判断规则：
    1. 模板编号前缀为 1510 或 1015，且后缀包含 XK-1 或 XK-2 → 标准形
    2. 模板编号前缀为 15 → 标准形
    3. 其余 → 异形
    """
    tn = str(template_no).upper()

    # 规则1：前缀 1510 或 1015 且后缀含 XK-1/XK-2
    if prefix in (1510, 1015):
        if re.search(r'XK-[12]', template_no, re.IGNORECASE):
            return '标准'

    # 规则2：前缀为 15
    if prefix == 15:
        return '标准'

    return '异形'


def _judge_yinjiao_general(prefix):
    """
    阴角通用规格（排除 ICV/SLV）判断规则：
    模板编号前缀数字在 YINJIAO_STANDARD_PREFIXES 中 → 标准形
    否则 → 异形
    """
    if prefix in YINJIAO_STANDARD_PREFIXES:
        return '标准'
    return '异形'


def _judge_yinjiao_by_prefix(spec, template_no, prefix):
    """
    阴角判断入口，根据规格选择判断路径：
    - ICV/SLV → 专用规则
    - SL/IC/其他阴角 → 通用规则（前缀数字判断）
    """
    s = str(spec).strip().upper()
    if s in YINJIAO_ICV_SLV_SPECS:
        return _judge_yinjiao_icv_slv(template_no, prefix)
    return _judge_yinjiao_general(prefix)


# 保留旧名兼容
def _judge_yinjiao(spec, template_no):
    prefix = _extract_prefix_number(template_no)
    return _judge_yinjiao_by_prefix(spec, template_no, prefix)


# ---- 压槽判断（用前缀数字） ----
YACAO_STANDARD_PATTERNS = [
    r'\bYC\b', r'\bYCX?\b',
    r'20\*150', r'20\*160YC', r'20\*50', r'4\*100', r'8\*100',
    r'8\*50', r'ZP100', r'30\*50', r'40\*50', r'10\*110',
]

def _judge_yacao_by_prefix(template_no, prefix):
    for pat in YACAO_STANDARD_PATTERNS:
        if re.search(pat, template_no, re.IGNORECASE):
            return '标准'
    return '异形'

# 保留旧名兼容
def _judge_yacao(template_no):
    return _judge_yacao_by_prefix(template_no, _extract_prefix_number(template_no))


# ---- 一体型材判断（用前缀数字） ----
YITI_STANDARD_PATTERNS = [
    r'200\s*N4', r'200\s*M[1-4]', r'250\s*M[1-4]', r'250\s*M6',
    r'300\s*M4', r'300\s*M6', r'300\s*M2',
    r'\bBYZ\b', r'\bN2\b', r'\bN2DS\b', r'\bN2YZ\b', r'\bN3\b',
    r'\bN3DS\b', r'\bN3X\b', r'\bN5\b', r'\bN5DS\b', r'\bN6\b',
    r'\bN6DS\b', r'\bN6X\b', r'\bN7\b', r'\bYC3X\b',
]

def _judge_yiti_by_prefix(template_no, prefix):
    for pat in YITI_STANDARD_PATTERNS:
        if re.search(pat, template_no, re.IGNORECASE):
            return '标准'
    return '标准'  # 一体型材基本属于标准形

# 保留旧名兼容
def _judge_yiti(template_no):
    return _judge_yiti_by_prefix(template_no, _extract_prefix_number(template_no))


# ---- R角判断（仅按宽度字段） ----
R_STANDARD_WIDTHS = {40, 45, 50, 85}  # 宽度字段标准值集合

def _judge_r_angle_by_prefix(template_no, prefix, width=None):
    """
    R角判断规则（仅保留宽度字段判断）：
    1. 宽度字段等于 40/45/50/85 → 标准形
    2. 其他 → 异形
    （已移除：模板编号含40R/50R/85R/45R字样判断）
    （已移除：模板编号前缀数字匹配判断）
    """
    # 唯一判断：宽度字段等于标准值（40/45/50/85）
    if width is not None and width in {40, 45, 50, 85}:
        return '标准'
    return '异形'

# 保留旧名兼容
def _judge_r_angle(template_no, width):
    prefix = _extract_prefix_number(template_no)
    return _judge_r_angle_by_prefix(template_no, prefix, width)


# ---- 配件判断（用前缀数字） ----
ACCESSORIES_STANDARD_PATTERNS = [
    r'150DP', r'150龙骨', r'19510L', r'\bBB\b', r'\bBKS\b',
    r'\bDP\b', r'\bEB\b', r'\bMB\b', r'BB锁',
]

def _judge_accessories_by_prefix(template_no, prefix):
    for pat in ACCESSORIES_STANDARD_PATTERNS:
        if re.search(pat, template_no, re.IGNORECASE):
            return '标准'
    return '异形'

# 保留旧名兼容
def _judge_accessories(template_no):
    return _judge_accessories_by_prefix(template_no, _extract_prefix_number(template_no))


# ============================================================
# 5. 开料尺寸（K列）判定
# ============================================================

def get_cutting_size(row: dict, shape: str) -> str:
    """
    根据规则判断开料尺寸（K列）
    """
    spec = str(row.get('规格', '')).strip().upper()
    template_no = str(row.get('模板编号', '')).strip()
    drawing = str(row.get('加工图号', '')).strip()
    has_drawing = drawing and drawing.lower() not in ('nan', 'none', '')

    # 异形
    if shape == '异形':
        if has_drawing:
            return '按图加工'
        else:
            return '破板生产'

    # 标准形
    if shape == '标准':
        if has_drawing:
            return '按图加工'
        else:
            return '正常尺寸'

    return '正常尺寸'


# ============================================================
# 6. 子分组（物流卡隔离）
# ============================================================

# P板特殊类型：需要单独放置的规格
# 【核心原则】隔离性设置优先于最大包件数拆分算法
# 即：被隔离的规格必须单独成组，不参与跨规格的最大包件数合并计算
# 注意：60限制规则已简化，只保留动态条件（多规格混装/单规格多宽度）
P_BOARD_ISOLATED = {
    # GY, DB, TBEC, TBYC, BP, BD, KA, WA, BA, WRA 已取消隔离组
    # 全部按正常规格规则处理
}

# P板需要尽量放在一起的规格（KA/WA/BA/WRA）
# 宽度200且模板编号后缀带DX或SX，判定为标准形
# 注意：60限制规则已简化，按正常规格规则处理
P_BOARD_KAWA_SPECS = set()  # 已取消

# 阴角特殊类型：SP/SPE 单独放置
YINJIAO_ISOLATED = {
    'SP': 'yinjiao_sp_spe',
    'SPE': 'yinjiao_sp_spe',
    'CJ': 'yinjiao_cj',
    # SC, SCE 已取消隔离组，按正常规格规则处理
}

# 配件特殊类型：BB锁/DP/EB/MB 单独放置
ACCESSORIES_ISOLATED = {
    'BB锁': 'accessories_bb_lock',
    'DP': 'accessories_dp',      # DP 单独一张
    'EB': 'accessories_eb',      # EB 单独一张
    'MB': 'accessories_mb',      # MB 单独一张
}


def get_sub_group(spec: str, shape: str, category: str, template_no: str = '', drawing_no: str = '',
                  bracket_qty_over_threshold: bool = True,
                  xie_qty_over_threshold: bool = True,
                  jin_qty_over_threshold: bool = True,
                  is_hk_project: bool = False) -> str:
    """
    返回子分组标识（用于同大类内的物流卡隔离）

    子分组规则：
    - P板：
        - GY/DB → 'p_board_gy_db___<shape>'（单独一张）
        - TBEC/TBYC → 'p_board_tb___<shape>'（单独一张）
        - DP → 'p_board_dp___<shape>'（单独一张）
        - BP → 'p_board_bp___<shape>'（单独一张）
        - BD → 'p_board_bd___<shape>'（单独一张）
        - WR/W 且模板编号含 K → 'p_board_wr_w_k___<shape>'（单独一张）
        - KA/WA/BA/WRA → 'p_board_kawa___<shape>'（尽量放一起）
        - 其余 → 'p_board___<shape>'
    - 阴角：
        - SP/SPE → 'yinjiao_sp_spe___<shape>'（单独一张，直接异形）
        - SC/SCE → 'yinjiao_sc_sce___<shape>'（放在一起）
        - CJ → 'yinjiao_cj___<shape>'（单独一张）
        - 其余 → 'yinjiao___<shape>'
    - 配件：
        - BB锁 → 'accessories_bb_lock___<shape>'（单独一张）
        - 其余 → 'accessories___<shape>'
    - 其他大类 → '<category>___<shape>'

    bracket_qty_over_threshold:
        控制中文方括号规则是否触发独立分组。
        由调用方（process_data）预先统计该括号内容在同大类同形类下的数量总和：
        - True（默认）：数量总和 > 3，触发独立分组
        - False：数量总和 ≤ 3，不触发独立分组，继续走后续常规规则

    xie_qty_over_threshold:
        控制模板编号含"斜"的行是否触发独立分组。
        由调用方（process_data）预先统计同大类同形类下含"斜"行的数量总和：
        - True（默认）：数量总和 > 3，触发独立分组
        - False：数量总和 ≤ 3，不触发独立分组，继续走后续常规规则

    jin_qty_over_threshold:
        控制模板编号含"筋"的行是否触发独立分组。
        由调用方（process_data）预先统计同大类同形类下含"筋"行的数量总和：
        - True（默认）：数量总和 > 3，触发独立分组
        - False：数量总和 ≤ 3，不触发独立分组，继续走后续常规规则

    is_hk_project:
        是否为香港项目（文件名含"香港"）。香港项目下 WR 规格强制单独分组，
        不受 WR+K 等常规 p_board 规则影响，保证 WR 独立成一张物流卡。
    """
    s = str(spec).strip().upper()
    template_no_upper = str(template_no).strip().upper()
    drawing_no_upper = str(drawing_no).strip().upper()

    # ---- 通用规则：加工图号含 "A" → 单独分组（所有大类适用）----
    if 'A' in drawing_no_upper:
        return f"{category}_drawing_a___{shape}"

    # ---- 通用规则：模板编号含 XC 或 YC → 单独分组（所有大类适用）----
    # 注意：是看"模板编号"列，不是规格列
    if 'XC' in template_no_upper or 'YC' in template_no_upper:
        return f"{category}_xc_yc___{shape}"

    # ---- 通用规则：模板编号含中文方括号 ----
    # 仅当同大类同形类下该括号内容数量总和 > 5 时，才触发独立分组
    # bracket_qty_over_threshold 由 process_data 预聚合后传入
    bracket_match = re.search(r'\[([\u4e00-\u9fa5\uff01-\uff5e\w\s]+)\]', template_no)
    if bracket_match and bracket_qty_over_threshold:
        bracket_content = bracket_match.group(1).strip()
        # 数量超过阈值：独立分组，相同括号内容的行归为一组
        return f"{category}_bracket_{bracket_content}___{shape}"
    # bracket_match 存在但 bracket_qty_over_threshold=False：
    # 数量未超过阈值，不独立分组，继续走后续常规规则

    # ---- 通用规则：模板编号含"斜" → 独立分组（所有大类适用）----
    # 仅当同大类同形类下含"斜"行的数量总和 > 3 时，才触发独立分组
    if '斜' in template_no and xie_qty_over_threshold:
        return f"{category}_xie___{shape}"

    # ---- 通用规则：模板编号含"筋" → 独立分组（所有大类适用）----
    # 仅当同大类同形类下含"筋"行的数量总和 > 3 时，才触发独立分组
    if '筋' in template_no and jin_qty_over_threshold:
        return f"{category}_jin___{shape}"

    # ---- 规格为 YC 时的分组（保持原有逻辑）----
    if s == 'YC':
        return f"{category}_yc___{shape}"

    if category == 'p_board':
        # ---- 香港项目：WR 规格强制单独分组 ----
        # 香港项目下 WR 不受 WR+K / W+K 规则影响，强制独立成一张物流卡
        if is_hk_project and s == 'WR':
            return f"p_board_wr_hk___{shape}"

        # WR 且模板编号含 K → 单独分组
        if s == 'WR' and 'K' in template_no_upper:
            return f"p_board_wr_k___{shape}"
        # W 且模板编号含 K → 单独分组
        if s == 'W' and 'K' in template_no_upper:
            return f"p_board_w_k___{shape}"
        if s in P_BOARD_ISOLATED:
            sub = P_BOARD_ISOLATED[s]
        elif s in P_BOARD_KAWA_SPECS:
            sub = 'p_board_kawa'
        else:
            sub = 'p_board'
        return f"{sub}___{shape}"

    elif category == 'yinjiao':
        if s in YINJIAO_ISOLATED:
            sub = YINJIAO_ISOLATED[s]
        else:
            sub = 'yinjiao'
        return f"{sub}___{shape}"

    elif category == 'accessories':
        # BB锁/DP/EB/MB特殊处理（需要匹配原始规格，不是大写）
        spec_raw = str(spec).strip()
        if spec_raw in ACCESSORIES_ISOLATED:
            sub = ACCESSORIES_ISOLATED[spec_raw]
        else:
            sub = 'accessories'
        return f"{sub}___{shape}"

    else:
        return f"{category}___{shape}"
