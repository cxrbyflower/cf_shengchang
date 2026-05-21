"""
最大包件数数据库管理模块
从Excel导入最大包件数查询表到SQLite数据库，并提供查询接口
"""
import os
import sys
import sqlite3
import pandas as pd
import re

# Windows 编码兼容：禁用所有 print 输出
def _safe_print(msg):
    """安全打印，避免 Windows 编码问题"""
    pass  # 完全禁用

print = _safe_print


# 数据库文件路径
DB_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'max_qty_rules.db')
EXCEL_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '最大包件数查询表.xlsx')


def init_database():
    """
    初始化数据库，创建最大包件数规则表
    """
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    
    # 创建规则表
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS max_qty_rules (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            buwei TEXT,              -- 部位（墙、梁节点、楼梯、K板、吊模、楼面等）
            spec TEXT NOT NULL,      -- 规格代码（单个规格，如 B、WR 等）
            width_min INTEGER,       -- 宽度最小值（NULL表示不分宽度）
            width_max INTEGER,       -- 宽度最大值（NULL表示不分宽度）
            width_values TEXT,       -- 特定宽度值列表（JSON格式，如 [100,150,200]）
            length_min INTEGER,      -- 长度最小值（NULL表示不分长度）
            length_max INTEGER,      -- 长度最大值（NULL表示不分长度）
            max_qty INTEGER NOT NULL,-- 最大包件数（99999表示按清单数量放一起）
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    
    # 创建索引
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_spec ON max_qty_rules(spec)')
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_width ON max_qty_rules(width_min, width_max)')
    
    conn.commit()
    conn.close()


def _parse_width(width_str):
    """
    解析宽度范围
    返回: (width_min, width_max, width_values)
    例如: "50-250" -> (50, 250, NULL)
          "不分宽度" -> (NULL, NULL, NULL)
          "100、150、200" -> (NULL, NULL, "[100,150,200]")
          "200" -> (200, 200, NULL)
    """
    if pd.isna(width_str):
        return None, None, None
    
    width_str = str(width_str).strip()
    
    if '不分宽度' in width_str or width_str == '':
        return None, None, None
    
    # 处理 "100、150、200" 这种格式
    if '、' in width_str:
        try:
            values = sorted([int(x.strip()) for x in width_str.split('、')])
            return None, None, str(values)
        except:
            return None, None, None
    
    # 处理 "1010-1519" 这种范围格式
    if '-' in width_str:
        try:
            parts = width_str.split('-')
            if len(parts) == 2:
                min_w = int(parts[0].strip())
                max_w = int(parts[1].strip())
                return min_w, max_w, None
        except:
            pass
    
    # 单个数值
    try:
        w = int(width_str)
        return w, w, None
    except:
        pass
    
    return None, None, None


def _parse_length(length_str):
    """
    解析长度范围
    返回: (length_min, length_max)
    """
    if pd.isna(length_str):
        return None, None
    
    length_str = str(length_str).strip()
    
    if '不分长度' in length_str or length_str == '':
        return None, None
    
    # 处理 "小于500"
    if '小于' in length_str:
        try:
            max_len = int(re.search(r'\d+', length_str).group())
            return 0, max_len
        except:
            return None, None
    
    # 处理 "500-1000" 这种范围格式
    if '-' in length_str:
        try:
            parts = length_str.split('-')
            if len(parts) == 2:
                min_len = int(parts[0].strip())
                max_len = int(parts[1].strip())
                return min_len, max_len
        except:
            pass
    
    return None, None


def _parse_max_qty(qty_str):
    """
    解析包数量
    返回: 整数或 99999（表示按清单数量放一起）
    """
    if pd.isna(qty_str):
        return 99999
    
    qty_str = str(qty_str).strip()
    
    # 按清单数量放一起
    if '按清单' in qty_str or '不分' in qty_str:
        return 99999
    
    try:
        return int(float(qty_str))
    except:
        return 99999


def _parse_spec_list(spec_str):
    """
    解析规格列表
    例如: "B、BS、BD" -> ['B', 'BS', 'BD']
    """
    if pd.isna(spec_str):
        return []
    
    spec_str = str(spec_str).strip()
    specs = [s.strip().upper() for s in re.split(r'[、,，]+', spec_str)]
    return [s for s in specs if s]


def import_from_excel():
    """
    从Excel文件导入最大包件数规则到数据库
    """
    # 确保数据库已初始化
    init_database()
    
    # 读取Excel
    try:
        df = pd.read_excel(EXCEL_PATH, sheet_name='物流卡最大包件数查询表')
    except Exception as e:
        # 安全打印，避免Windows编码问题
        err_str = str(e).encode('utf-8', errors='replace').decode('utf-8', errors='replace')
        print(f"[ERROR] Failed to read Excel: {err_str}")
        return False

    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()

    # 清空旧数据
    cursor.execute('DELETE FROM max_qty_rules')

    # 导入新数据
    for _, row in df.iterrows():
        buwei = str(row.get('部位', '')).strip() if pd.notna(row.get('部位')) else ''
        spec_list = _parse_spec_list(row.get('规格', ''))
        width_min, width_max, width_values = _parse_width(row.get('宽度', ''))
        length_min, length_max = _parse_length(row.get('长度', ''))
        max_qty = _parse_max_qty(row.get('包数量', ''))

        # 为每个规格插入一条记录
        for spec in spec_list:
            cursor.execute('''
                INSERT INTO max_qty_rules
                (buwei, spec, width_min, width_max, width_values, length_min, length_max, max_qty)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ''', (buwei, spec, width_min, width_max, width_values, length_min, length_max, max_qty))

    conn.commit()
    conn.close()
    # 安全打印：只使用数字，避免编码问题
    print("[OK] Database initialized")
    return True


def get_max_qty_from_db(spec: str, width=None, length=None) -> int:
    """
    从数据库查询某规格+宽度+长度的最大包件数
    
    参数:
        spec: 规格代码（如 B、WR 等）
        width: 宽度（可选）
        length: 长度（可选）
    
    返回:
        最大包件数，如果未找到则返回 99999
    """
    # 确保数据库已初始化
    if not os.path.exists(DB_PATH):
        init_database()
        import_from_excel()
    
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    
    spec_up = str(spec).strip().upper()
    
    # 转换宽度和长度
    try:
        w = int(float(str(width))) if width is not None and str(width).strip() not in ('', 'nan', 'None') else None
    except:
        w = None
    
    try:
        l = int(float(str(length))) if length is not None and str(length).strip() not in ('', 'nan', 'None') else None
    except:
        l = None
    
    # 构建查询
    query = 'SELECT max_qty, width_min, width_max, width_values, length_min, length_max FROM max_qty_rules WHERE spec = ?'
    params = [spec_up]
    
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()
    
    if not rows:
        return 99999  # 未找到规则，返回大数（不截断）
    
    matched = []
    for max_qty, width_min, width_max, width_values, length_min, length_max in rows:
        # 检查宽度匹配
        width_match = False
        if width_min is None and width_max is None and width_values is None:
            # 不分宽度
            width_match = True
        elif width_values is not None:
            # 特定宽度值列表
            try:
                values = eval(width_values)
                width_match = w is not None and w in values
            except:
                width_match = False
        elif width_min is not None and width_max is not None:
            # 宽度范围
            width_match = w is not None and width_min <= w <= width_max
        
        # 检查长度匹配
        length_match = False
        if length_min is None and length_max is None:
            # 不分长度
            length_match = True
        elif length_min is not None and length_max is not None:
            # 长度范围 - 如果未提供长度参数，也视为匹配
            if l is None:
                length_match = True  # 未提供长度时，匹配所有长度规则
            else:
                length_match = length_min <= l <= length_max
        
        if width_match and length_match:
            matched.append(max_qty)
    
    if matched:
        return min(matched)  # 取最严格的（最小值）
    
    return 99999  # 未匹配到规则


def get_all_rules():
    """
    获取所有规则（用于调试）
    """
    if not os.path.exists(DB_PATH):
        return []
    
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute('SELECT * FROM max_qty_rules ORDER BY spec, width_min')
    rows = cursor.fetchall()
    conn.close()
    return rows


# 初始化导入（首次导入）
if __name__ == '__main__':
    import_from_excel()
    print("数据库初始化完成")
    
    # 测试查询
    print("\n测试查询:")
    print(f"B 宽度 200: {get_max_qty_from_db('B', 200)}")
    print(f"WR 宽度 400: {get_max_qty_from_db('WR', 400)}")
    print(f"EC: {get_max_qty_from_db('EC')}")
    print(f"BP 宽度 200: {get_max_qty_from_db('BP', 200)}")
