"""
铁件分类器
- 大类识别：背楞 / 吊模铁件
- 部位识别：从文件名提取
- 规格定义与分组
- 标准形 / 异形 判断
"""
import re


# ============================================================
# 1. 规格定义
# ============================================================

# 背楞规格
BL_STANDARD_SPECS = {'WL'}                          # 标准形铁背楞
BL_YIXING_GROUP_WLC = {'WLC', 'WLCE'}              # 异形，两个放同一分组
BL_YIXING_SOLO_SPECS = {'WLU', 'WLUE', 'WLZ', 'WLZE', 'KWL', 'SWL'}  # 异形，各自独立分组
BL_ALL_SPECS = BL_STANDARD_SPECS | BL_YIXING_GROUP_WLC | BL_YIXING_SOLO_SPECS

# 吊模铁件规格（均视作标准形，文件名中通过"铁件吊模"判断）
DM_SPECS = {'FB', 'FBS', 'FG', 'FKJ', 'JT', 'ZT'}

# ============================================================
# 2. 部位代号映射
# ============================================================

# 背楞区号首字母 → 部位
ZONE_PREFIX_TO_POSITION = {
    'Q': '墙',
    'K': 'K板',
    'L': '梁',
    'T': '楼梯',
    'JD': '节点',
    'Z': '阵',
}

# 文件名关键词 → 部位（背楞）
FILENAME_POSITION_MAP = [
    ('节点', '节点'),
    ('楼梯', '楼梯'),
    ('K板', 'K板'),
    ('梁', '梁'),
    ('阵', '阵'),
    ('墙', '墙'),
]


# ============================================================
# 3. 大类识别
# ============================================================

def detect_category(filename: str) -> str:
    """
    从文件名判断铁件大类
    返回: 'bl'（背楞）/ 'dm'（吊模）/ 'unknown'
    """
    name = filename or ''
    if '背楞' in name:
        return 'bl'
    if '铁件吊模' in name or '吊模' in name:
        return 'dm'
    return 'unknown'


# ============================================================
# 4. 部位识别（背楞）
# ============================================================

def detect_bl_position(filename: str) -> str:
    """
    从文件名中识别背楞部位
    返回：'墙' / 'K板' / '梁' / '楼梯' / '节点' / '阵' / 'unknown'
    优先匹配更长的关键词（如'节点'先于'节'）
    """
    name = filename or ''
    for keyword, pos in FILENAME_POSITION_MAP:
        if keyword in name:
            return pos
    return 'unknown'


def detect_bl_staircase_label(filename: str) -> str:
    """
    识别楼梯编号标签，如 T1 / T2 等，用于构造"楼梯T1背楞"
    若无法识别则返回空字符串
    """
    name = filename or ''
    m = re.search(r'楼梯\s*(T\d+)', name, re.IGNORECASE)
    if m:
        return m.group(1).upper()
    return ''


# ============================================================
# 5. 区号提取（背楞）
# ============================================================

def extract_zone_letter(zone_str: str) -> str:
    """
    从背楞区号字段内容中提取区号信息（大写字母）
    例：'AK1-47-H5' → 'A'
        'CQ6-10-H2' → 'C'
        'BT3-12' → 'B'
    规则：取首个大写字母（即最前面的字母序列的第一个字符）
    """
    if not zone_str or str(zone_str).strip() in ('', 'nan', 'None'):
        return ''
    s = str(zone_str).strip()
    # 提取开头连续大写字母序列的第一个字符作为区号
    m = re.match(r'^([A-Za-z])', s)
    if m:
        return m.group(1).upper()
    return ''


def extract_position_from_zone(zone_str: str) -> str:
    """
    从背楞区号字段内容中提取部位代号（区号首字母后面紧跟的部位字母）
    例：'AK1-47-H5' → 'K'（K板）
        'CQ6-10-H2' → 'Q'（墙）
        'BT3-12' → 'T'（楼梯）
    """
    if not zone_str or str(zone_str).strip() in ('', 'nan', 'None'):
        return ''
    s = str(zone_str).strip()
    # 开头：区号字母 + 部位字母（1~2个大写字母）
    # 如 AK1, CQ6, BT3, AJD1（JD=节点）
    m = re.match(r'^[A-Za-z]([A-Za-z]{1,2})', s)
    if m:
        return m.group(1).upper()
    return ''


# ============================================================
# 6. 背楞：规格分组键
# ============================================================

def get_bl_spec_group(spec: str) -> str:
    """
    返回背楞规格的分组键
    - WL → 'WL'（标准形单独分组）
    - WLC / WLCE → 'WLC_GROUP'（合并为同一异形分组）
    - WLU / WLUE / WLZ / WLZE / KWL / SWL → 各自独立 ('WLU'/'WLUE'/...)
    """
    s = str(spec).strip().upper()
    if s in BL_YIXING_GROUP_WLC:
        return 'WLC_GROUP'
    return s


# ============================================================
# 7. 标准形 / 异形 判断
# ============================================================

def is_bl_yixing(spec: str, bl_name: str = '') -> bool:
    """
    判断背楞是否为异形
    规则：
      1. 背楞名称（B列）包含 'YX' → 异形
      2. 规格属于异形规格集合 → 异形
      3. 否则 → 标准形
    """
    # 规则1：B列背楞名称含 YX
    if bl_name and 'YX' in str(bl_name).upper():
        return True
    # 规则2：规格本身是异形规格
    s = str(spec).strip().upper()
    if s in BL_YIXING_GROUP_WLC or s in BL_YIXING_SOLO_SPECS:
        return True
    return False


def is_dm_yixing(spec: str) -> bool:
    """
    吊模铁件标准/异形判断（当前规格列表均为标准形，保留扩展点）
    """
    return False


# ============================================================
# 8. 构造排单标识
# ============================================================

def make_bl_identifier_wall(position_name: str, zone: str, group_no: int) -> str:
    """
    构造墙背楞排单标识：#墙背楞A区-1
    """
    return f'#{position_name}背楞{zone}区-{group_no}'


def make_bl_identifier_other(position_label: str, group_no: int) -> str:
    """
    构造非墙背楞排单标识：K板背楞-1 / 楼梯T1背楞-1 / 节点背楞-2
    """
    return f'{position_label}背楞-{group_no}'


def make_dm_identifier(group_no: int) -> str:
    """
    构造吊模铁件排单标识：吊模铁件-1
    """
    return f'吊模铁件-{group_no}'
