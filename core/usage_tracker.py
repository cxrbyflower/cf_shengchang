"""
使用记录追踪模块
- 记录访问 IP、会话时间、操作事件
- 数据存储在 SQLite（usage_log.db）
"""
import sqlite3
import uuid
from datetime import datetime
from pathlib import Path

# 数据库路径（项目根目录）
DB_PATH = Path(__file__).parent.parent / "usage_log.db"


# ============================================================
# 数据库初始化
# ============================================================

def _get_conn() -> sqlite3.Connection:
    """获取数据库连接（带超时防锁）"""
    conn = sqlite3.connect(str(DB_PATH), timeout=10, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """初始化数据库表（幂等操作）"""
    with _get_conn() as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS sessions (
                session_id   TEXT PRIMARY KEY,
                ip           TEXT,
                user_agent   TEXT,
                start_time   TEXT,
                last_seen    TEXT,
                end_time     TEXT
            );

            CREATE TABLE IF NOT EXISTS events (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                session_id   TEXT,
                event_type   TEXT,
                event_detail TEXT,
                file_name    TEXT,
                elapsed_sec  REAL,
                created_at   TEXT
            );

            CREATE INDEX IF NOT EXISTS idx_sessions_start ON sessions(start_time);
            CREATE INDEX IF NOT EXISTS idx_events_session ON events(session_id);
            CREATE INDEX IF NOT EXISTS idx_events_created ON events(created_at);
        """)


# ============================================================
# 会话管理
# ============================================================

def start_session(ip: str, user_agent: str = "") -> str:
    """
    新建会话，返回 session_id。
    若同一 IP 在最近 30 分钟内已有会话，则复用该会话。
    """
    init_db()
    now_str = _now()

    with _get_conn() as conn:
        # 查找近 30 分钟内同 IP 的最新会话
        row = conn.execute("""
            SELECT session_id FROM sessions
            WHERE ip = ?
              AND last_seen >= datetime(?, '-30 minutes')
            ORDER BY last_seen DESC
            LIMIT 1
        """, (ip, now_str)).fetchone()

        if row:
            session_id = row["session_id"]
            conn.execute(
                "UPDATE sessions SET last_seen = ? WHERE session_id = ?",
                (now_str, session_id)
            )
        else:
            session_id = str(uuid.uuid4())
            conn.execute("""
                INSERT INTO sessions (session_id, ip, user_agent, start_time, last_seen)
                VALUES (?, ?, ?, ?, ?)
            """, (session_id, ip, user_agent, now_str, now_str))

    return session_id


def heartbeat(session_id: str):
    """更新会话最后活跃时间"""
    with _get_conn() as conn:
        conn.execute(
            "UPDATE sessions SET last_seen = ? WHERE session_id = ?",
            (_now(), session_id)
        )


# ============================================================
# 事件记录
# ============================================================

def log_event(session_id: str, event_type: str,
              event_detail: str = "", file_name: str = "",
              elapsed_sec: float = 0.0):
    """
    记录一次操作事件。

    event_type 建议值：
        page_visit   - 页面访问
        gen_cards    - 生成物流卡
        gen_record   - 生成打包清单记录表
        gen_label    - 生成导入标签数据表
        download     - 下载文件
        rule_query   - 规则查询
    """
    init_db()
    with _get_conn() as conn:
        conn.execute("""
            INSERT INTO events (session_id, event_type, event_detail, file_name, elapsed_sec, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (session_id, event_type, event_detail, file_name, elapsed_sec, _now()))
        # 同步更新 last_seen
        conn.execute(
            "UPDATE sessions SET last_seen = ? WHERE session_id = ?",
            (_now(), session_id)
        )


# ============================================================
# 查询接口
# ============================================================

def query_sessions(days: int = 30, limit: int = 500) -> list[dict]:
    """
    查询最近 N 天的会话列表，按最后活跃时间倒序。
    返回字段：session_id, ip, start_time, last_seen, duration_min, event_count
    """
    init_db()
    with _get_conn() as conn:
        rows = conn.execute("""
            SELECT
                s.session_id,
                s.ip,
                s.user_agent,
                s.start_time,
                s.last_seen,
                ROUND(
                    (julianday(s.last_seen) - julianday(s.start_time)) * 1440, 1
                ) AS duration_min,
                COUNT(e.id) AS event_count
            FROM sessions s
            LEFT JOIN events e ON s.session_id = e.session_id
            WHERE s.start_time >= datetime('now', ?)
            GROUP BY s.session_id
            ORDER BY s.last_seen DESC
            LIMIT ?
        """, (f"-{days} days", limit)).fetchall()
    return [dict(r) for r in rows]


def query_events(session_id: str = None, days: int = 7,
                 event_type: str = None, limit: int = 1000) -> list[dict]:
    """
    查询事件记录，支持按 session_id / event_type 过滤。
    """
    init_db()
    conditions = ["e.created_at >= datetime('now', ?)"]
    params: list = [f"-{days} days"]

    if session_id:
        conditions.append("e.session_id = ?")
        params.append(session_id)
    if event_type:
        conditions.append("e.event_type = ?")
        params.append(event_type)

    where = " AND ".join(conditions)

    with _get_conn() as conn:
        rows = conn.execute(f"""
            SELECT
                e.id,
                e.session_id,
                s.ip,
                e.event_type,
                e.event_detail,
                e.file_name,
                e.elapsed_sec,
                e.created_at
            FROM events e
            JOIN sessions s ON e.session_id = s.session_id
            WHERE {where}
            ORDER BY e.created_at DESC
            LIMIT ?
        """, params + [limit]).fetchall()
    return [dict(r) for r in rows]


def query_stats(days: int = 30) -> dict:
    """
    返回统计摘要：
        total_sessions, total_events, unique_ips,
        gen_cards_count, gen_record_count, gen_label_count,
        active_today
    """
    init_db()
    with _get_conn() as conn:
        base = f"datetime('now', '-{days} days')"

        total_sessions = conn.execute(
            f"SELECT COUNT(*) FROM sessions WHERE start_time >= {base}"
        ).fetchone()[0]

        total_events = conn.execute(
            f"SELECT COUNT(*) FROM events WHERE created_at >= {base}"
        ).fetchone()[0]

        unique_ips = conn.execute(
            f"SELECT COUNT(DISTINCT ip) FROM sessions WHERE start_time >= {base}"
        ).fetchone()[0]

        def _event_cnt(etype):
            return conn.execute(
                f"SELECT COUNT(*) FROM events WHERE event_type=? AND created_at >= {base}",
                (etype,)
            ).fetchone()[0]

        active_today = conn.execute(
            "SELECT COUNT(*) FROM sessions WHERE last_seen >= datetime('now', '-1 days')"
        ).fetchone()[0]

    return {
        "total_sessions": total_sessions,
        "total_events": total_events,
        "unique_ips": unique_ips,
        "gen_cards_count": _event_cnt("gen_cards"),
        "gen_record_count": _event_cnt("gen_record"),
        "gen_label_count": _event_cnt("gen_label"),
        "active_today": active_today,
    }


def export_sessions_csv() -> str:
    """将会话记录导出为 CSV 字符串"""
    rows = query_sessions(days=365, limit=99999)
    if not rows:
        return "暂无数据"
    import csv, io
    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=rows[0].keys())
    writer.writeheader()
    writer.writerows(rows)
    return buf.getvalue()


# ============================================================
# 工具函数
# ============================================================

def _now() -> str:
    """返回当前 UTC+8 时间字符串（ISO 格式）"""
    from datetime import timezone, timedelta
    tz_cst = timezone(timedelta(hours=8))
    return datetime.now(tz_cst).strftime("%Y-%m-%d %H:%M:%S")
