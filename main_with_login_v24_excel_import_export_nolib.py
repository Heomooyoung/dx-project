"""
운영서버 오류 및 기능개선 이력관리 시스템
실행방법: python main.py
접근URL : http://localhost:5000
"""

import sqlite3
import os
import shutil
import json
import threading
import webbrowser
from datetime import datetime
import base64
import io
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except Exception:
    Workbook = None
    load_workbook = None
    get_column_letter = None
    HAS_OPENPYXL = False
import hashlib
import secrets
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

# ─────────────────────────────────────────────
# DB 경로
# ─────────────────────────────────────────────
# 기본은 스크립트 폴더에 data.db를 생성하지만,
# 스크립트 폴더가 쓰기 불가(예: Program Files, C:\Windows\System32 등)면
# 사용자 홈 폴더로 자동 fallback 합니다.
def _resolve_db_path():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    primary = os.path.join(script_dir, "data.db")

    if os.path.isdir(script_dir) and os.access(script_dir, os.W_OK):
        return primary

    home = os.path.expanduser("~")
    fallback_dir = os.path.join(home, "dx_history_system")
    os.makedirs(fallback_dir, exist_ok=True)
    fallback = os.path.join(fallback_dir, "data.db")

    try:
        if os.path.exists(primary) and not os.path.exists(fallback):
            shutil.copy2(primary, fallback)
    except Exception:
        pass

    return fallback

DB_PATH = _resolve_db_path()



# ─────────────────────────────────────────────
# 인증 유틸 (비밀번호 해시)
# ─────────────────────────────────────────────
def hash_password(password: str) -> str:
    """sha256(salt + password) 형태로 저장 (간단 구현)."""
    salt = secrets.token_hex(16)
    h = hashlib.sha256((salt + password).encode("utf-8")).hexdigest()
    return f"{salt}${h}"

def verify_password(password: str, stored: str) -> bool:
    try:
        salt, h = stored.split("$", 1)
    except ValueError:
        return False
    calc = hashlib.sha256((salt + password).encode("utf-8")).hexdigest()
    return secrets.compare_digest(calc, h)

def new_sid() -> str:
    return secrets.token_urlsafe(32)

# ─────────────────────────────────────────────
# DB 초기화
# ─────────────────────────────────────────────
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

class DBConnection:
    """DB 연결을 안전하게 관리하는 context manager"""
    def __init__(self):
        self.conn = None

    def __enter__(self):
        self.conn = get_db()
        return self.conn

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self.conn:
            try:
                if exc_type is None:
                    self.conn.commit()
                else:
                    self.conn.rollback()
            finally:
                self.conn.close()
        return False

def init_db():
    conn = get_db()
    c = conn.cursor()

    # 시스템 테이블
    c.execute("""
        CREATE TABLE IF NOT EXISTS systems (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL
        )
    """)

    # 메뉴 테이블
    c.execute("""
        CREATE TABLE IF NOT EXISTS menus (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            system_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            UNIQUE(system_id, name),
            FOREIGN KEY(system_id) REFERENCES systems(id)
        )
    """)

    # 유형(타입) 기준정보 테이블
    c.execute("""
        CREATE TABLE IF NOT EXISTS record_types (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL
        )
    """)

    # 기본 유형 삽입
    c.execute("SELECT COUNT(*) as cnt FROM record_types")
    if c.fetchone()["cnt"] == 0:
        for t in ['오류','기능 추가','기타']:
            c.execute("INSERT OR IGNORE INTO record_types (name) VALUES (?)", (t,))

    # 이력 테이블
    c.execute("""
        CREATE TABLE IF NOT EXISTS records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            system_id INTEGER NOT NULL,
            menu_id INTEGER NOT NULL,
            type TEXT NOT NULL,
            title TEXT NOT NULL,
            description TEXT DEFAULT '',
            reproduce_steps TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT '접수',
            priority TEXT NOT NULL DEFAULT '중',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            action_taken TEXT DEFAULT '',
            action_by TEXT DEFAULT '',
            action_image_data TEXT DEFAULT '',
            action_file_name TEXT DEFAULT '',
            action_file_data TEXT DEFAULT '',
            image_data TEXT DEFAULT '',
            created_by TEXT DEFAULT '',
            reproduction_steps TEXT DEFAULT '',
            file_name TEXT DEFAULT '',
            file_data TEXT DEFAULT '',
            FOREIGN KEY(system_id) REFERENCES systems(id),
            FOREIGN KEY(menu_id) REFERENCES menus(id)
        )
    """)

    # ── menus 테이블 system_id 마이그레이션 (시스템별 메뉴) ──
    mcols = [r["name"] for r in c.execute("PRAGMA table_info(menus)").fetchall()]
    if "system_id" not in mcols:
        try:
            c.execute("ALTER TABLE menus ADD COLUMN system_id INTEGER DEFAULT 1")
        except Exception:
            pass

        # 기존 데이터가 여러 시스템에서 동일 menu_id를 공유했을 수 있어,
        # records.system_id 기준으로 시스템별로 메뉴를 분리한다.
        try:
            menus_all = c.execute("SELECT id, name FROM menus").fetchall()
            for mr in menus_all:
                mid = mr["id"]; mname = mr["name"]
                sys_ids = [r["system_id"] for r in c.execute("SELECT DISTINCT system_id FROM records WHERE menu_id=? ORDER BY system_id", (mid,)).fetchall()]
                if not sys_ids:
                    # 사용 이력 없으면 첫 시스템으로
                    first_sys = c.execute("SELECT id FROM systems ORDER BY id LIMIT 1").fetchone()
                    c.execute("UPDATE menus SET system_id=? WHERE id=?", ((first_sys["id"] if first_sys else 1), mid))
                    continue
                # 원본을 첫 시스템에 귀속
                c.execute("UPDATE menus SET system_id=? WHERE id=?", (sys_ids[0], mid))
                # 나머지 시스템은 복제 후 records 재매핑
                for sid in sys_ids[1:]:
                    c.execute("INSERT INTO menus (system_id, name) VALUES (?, ?)", (sid, mname))
                    new_mid = c.lastrowid
                    c.execute("UPDATE records SET menu_id=? WHERE system_id=? AND menu_id=?", (new_mid, sid, mid))
        except Exception:
            pass



    # ── records 테이블 컬럼 마이그레이션 (기존 DB 호환) ──
    cols = [r["name"] for r in c.execute("PRAGMA table_info(records)").fetchall()]
    if "created_by" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN created_by TEXT DEFAULT ''")
    if "file_name" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN file_name TEXT DEFAULT ''")
    if "file_data" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN file_data TEXT DEFAULT ''")
    if "reproduce_steps" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN reproduce_steps TEXT DEFAULT ''")
    if "action_by" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN action_by TEXT DEFAULT ''")
    if "action_image_data" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN action_image_data TEXT DEFAULT ''")
    if "action_file_name" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN action_file_name TEXT DEFAULT ''")
    if "action_file_data" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN action_file_data TEXT DEFAULT ''")
    if "reproduction_steps" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN reproduction_steps TEXT DEFAULT ''")

    # ─────────────────────────────────────────────
    # 사용자/세션 테이블 (로그인 기능)
    # ─────────────────────────────────────────────
    c.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            email TEXT DEFAULT '',
            full_name TEXT DEFAULT '',
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'ax',            -- 'admin' | 'ax' | 'dev'
            status TEXT NOT NULL DEFAULT 'pending',     -- 'pending' | 'approved' | 'rejected'
            created_at TEXT NOT NULL
        )
    """)
    # ── users 테이블 컬럼 마이그레이션 (기존 DB 호환) ──
    ucols = [r["name"] for r in c.execute("PRAGMA table_info(users)").fetchall()]
    if "email" not in ucols:
        c.execute("ALTER TABLE users ADD COLUMN email TEXT DEFAULT ''")
    if "full_name" not in ucols:
        c.execute("ALTER TABLE users ADD COLUMN full_name TEXT DEFAULT ''")
    
    # ── users 테이블 컬럼 마이그레이션 (기존 DB 호환) ──
    try:
        ucols = [r["name"] for r in c.execute("PRAGMA table_info(users)").fetchall()]
        if "email" not in ucols:
            c.execute("ALTER TABLE users ADD COLUMN email TEXT DEFAULT ''")
        if "full_name" not in ucols:
            c.execute("ALTER TABLE users ADD COLUMN full_name TEXT DEFAULT ''")
    except Exception:
        # 아주 오래된/깨진 DB라도 서버가 죽지 않게 방어
        pass

    c.execute("""
        CREATE TABLE IF NOT EXISTS sessions (
            sid TEXT PRIMARY KEY,
            user_id INTEGER NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY(user_id) REFERENCES users(id)
        )
    """)

    # ─────────────────────────────────────────────
    # 댓글 테이블 (1단계 기능)
    # ─────────────────────────────────────────────
    c.execute("""
        CREATE TABLE IF NOT EXISTS comments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            record_id INTEGER NOT NULL,
            user_id INTEGER NOT NULL,
            username TEXT NOT NULL,
            content TEXT NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY(record_id) REFERENCES records(id) ON DELETE CASCADE,
            FOREIGN KEY(user_id) REFERENCES users(id)
        )
    """)

    # ── records 테이블에 issue_number 컬럼 추가 (기존 DB 호환) ──
    cols = [r["name"] for r in c.execute("PRAGMA table_info(records)").fetchall()]
    if "issue_number" not in cols:
        c.execute("ALTER TABLE records ADD COLUMN issue_number TEXT DEFAULT ''")

    # ─────────────────────────────────────────────
    # 알림 테이블
    # ─────────────────────────────────────────────
    c.execute("""
        CREATE TABLE IF NOT EXISTS notifications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            record_id INTEGER NOT NULL,
            type TEXT NOT NULL,
            message TEXT NOT NULL,
            is_read INTEGER DEFAULT 0,
            created_at TEXT NOT NULL,
            FOREIGN KEY(user_id) REFERENCES users(id),
            FOREIGN KEY(record_id) REFERENCES records(id) ON DELETE CASCADE
        )
    """)

    # ─────────────────────────────────────────────
    # 변경 이력 테이블
    # ─────────────────────────────────────────────
    c.execute("""
        CREATE TABLE IF NOT EXISTS history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            record_id INTEGER NOT NULL,
            user_id INTEGER,
            username TEXT NOT NULL,
            action TEXT NOT NULL,
            old_value TEXT,
            new_value TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY(record_id) REFERENCES records(id) ON DELETE CASCADE
        )
    """)

    # 기본 관리자 계정 생성 (최초 1회)
    #  - ID: admin
    #  - PW: admin123!
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    c.execute("SELECT id FROM users WHERE username='admin'")
    if not c.fetchone():
        admin_pw = hash_password('admin123!')
        c.execute(
            "INSERT INTO users (username, password_hash, role, status, created_at) VALUES (?, ?, 'admin', 'approved', ?)",
            ('admin', admin_pw, now)
        )


    # 기본 시스템 S-MLD 삽입
    c.execute("SELECT id FROM systems WHERE name='S-MLD'")
    if not c.fetchone():
        c.execute("INSERT INTO systems (name) VALUES ('S-MLD')")
        sys_id = c.lastrowid

        default_menus = [
            "입찰투자비 조회",
            "입찰투자비 검토(개발)",
            "입찰투자비 검토(협력)",
            "템플릿 기준정보",
            "금형명 기준정보",
            "MASTER LIST",
            "금형 LIST 생성",
            "사양설명회",
            "업체선정 결과등록",
            "업체등록",
            "착수협의",
            "수축률 검토",
            "형체력 검토",
            "금형MASTER 완료",
            "칼라 사양관리",
            "EMBO사양",
            "문자각인",
            "금형일정관리",
            "투자비/금형 생성 기준정보",
            "양산처 사출기 정보",
            "고객사별 칼라 기준정보",
            "금형명 고객사 등록",
            "금형일정관리 기준정보",
            "형체력 기준정보",
            "기타"
        ]
        for m in default_menus:
            c.execute("INSERT OR IGNORE INTO menus (system_id, name) VALUES (?, ?)", (sys_id, m))

    conn.commit()
    conn.close()

# ─────────────────────────────────────────────
# API 핸들러 함수
# ─────────────────────────────────────────────
def api_get_types():
    conn = get_db()
    rows = conn.execute("SELECT * FROM record_types ORDER BY id").fetchall()
    conn.close()
    return [dict(r) for r in rows]

def api_add_type(data):
    name = (data.get('name') or '').strip()
    if not name:
        return {'error':'유형 이름을 입력해주세요'}
    conn=get_db()
    try:
        conn.execute("INSERT INTO record_types (name) VALUES (?)", (name,))
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        return {'error':'이미 존재하는 유형입니다'}
    rows=conn.execute("SELECT * FROM record_types ORDER BY id").fetchall()
    conn.close()
    return [dict(r) for r in rows]

def api_delete_type(data):
    tid = data.get('id')
    if not tid:
        return {'error':'id가 필요합니다'}
    conn=get_db()
    conn.execute("DELETE FROM record_types WHERE id=?", (tid,))
    conn.commit()
    rows=conn.execute("SELECT * FROM record_types ORDER BY id").fetchall()
    conn.close()
    return [dict(r) for r in rows]

# ─────────────────────────────────────────────
# 댓글 API (1단계 기능)
# ─────────────────────────────────────────────
def api_get_comments(record_id):
    """특정 이력의 댓글 목록 조회"""
    try:
        with DBConnection() as conn:
            rows = conn.execute(
                "SELECT * FROM comments WHERE record_id=? ORDER BY created_at ASC",
                (record_id,)
            ).fetchall()
            return [dict(r) for r in rows]
    except Exception as e:
        print(f"[오류] 댓글 조회 실패: {e}")
        return []

def api_add_comment(data, user):
    """댓글 추가"""
    try:
        record_id = data.get('record_id')
        content = (data.get('content') or '').strip()

        if not record_id or not content:
            return {'error': '필수 항목을 입력해주세요'}

        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        with DBConnection() as conn:
            conn.execute(
                "INSERT INTO comments (record_id, user_id, username, content, created_at) VALUES (?, ?, ?, ?, ?)",
                (record_id, user['id'], user['username'], content, now)
            )

            # 추가된 댓글 목록 반환
            rows = conn.execute(
                "SELECT * FROM comments WHERE record_id=? ORDER BY created_at ASC",
                (record_id,)
            ).fetchall()
            return [dict(r) for r in rows]
    except Exception as e:
        print(f"[오류] 댓글 추가 실패: {e}")
        return {'error': '댓글 추가 중 오류가 발생했습니다'}

def api_delete_comment(data, user):
    """댓글 삭제 (본인 또는 관리자만)"""
    try:
        comment_id = data.get('id')
        if not comment_id:
            return {'error': 'id가 필요합니다'}

        with DBConnection() as conn:
            # 댓글 정보 확인
            comment = conn.execute("SELECT * FROM comments WHERE id=?", (comment_id,)).fetchone()
            if not comment:
                return {'error': '댓글을 찾을 수 없습니다'}

            # 권한 확인 (본인 또는 관리자)
            if comment['user_id'] != user['id'] and user.get('role') != 'admin':
                return {'error': '삭제 권한이 없습니다'}

            record_id = comment['record_id']
            conn.execute("DELETE FROM comments WHERE id=?", (comment_id,))

            # 남은 댓글 목록 반환
            rows = conn.execute(
                "SELECT * FROM comments WHERE record_id=? ORDER BY created_at ASC",
                (record_id,)
            ).fetchall()
            return [dict(r) for r in rows]
    except Exception as e:
        print(f"[오류] 댓글 삭제 실패: {e}")
        return {'error': '댓글 삭제 중 오류가 발생했습니다'}

# ─────────────────────────────────────────────
# 알림 API
# ─────────────────────────────────────────────
def api_get_notifications(user_id):
    """사용자의 알림 목록 조회"""
    try:
        with DBConnection() as conn:
            rows = conn.execute(
                """SELECT n.*, r.title as record_title, r.issue_number
                   FROM notifications n
                   LEFT JOIN records r ON n.record_id = r.id
                   WHERE n.user_id=?
                   ORDER BY n.created_at DESC LIMIT 50""",
                (user_id,)
            ).fetchall()
            return [dict(r) for r in rows]
    except Exception as e:
        print(f"[오류] 알림 조회 실패: {e}")
        return []

def api_mark_notification_read(data, user_id):
    """알림 읽음 처리"""
    try:
        notif_id = data.get('id')
        with DBConnection() as conn:
            conn.execute("UPDATE notifications SET is_read=1 WHERE id=? AND user_id=?", (notif_id, user_id))
            return {"success": True}
    except Exception as e:
        print(f"[오류] 알림 읽음 처리 실패: {e}")
        return {"error": "처리 실패"}

def api_mark_all_read(user_id):
    """모든 알림 읽음 처리"""
    try:
        with DBConnection() as conn:
            conn.execute("UPDATE notifications SET is_read=1 WHERE user_id=?", (user_id,))
            return {"success": True}
    except Exception as e:
        print(f"[오류] 알림 일괄 읽음 처리 실패: {e}")
        return {"error": "처리 실패"}

def create_notification(record_id, type_text, message, target_users=None):
    """알림 생성 헬퍼 함수"""
    try:
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = get_db()

        # target_users가 없으면 모든 사용자에게
        if not target_users:
            users = conn.execute("SELECT id FROM users WHERE status='approved'").fetchall()
            target_users = [u['id'] for u in users]

        for uid in target_users:
            conn.execute(
                "INSERT INTO notifications (user_id, record_id, type, message, created_at) VALUES (?, ?, ?, ?, ?)",
                (uid, record_id, type_text, message, now)
            )
        conn.commit()
        conn.close()
    except Exception as e:
        print(f"[오류] 알림 생성 실패: {e}")

# ─────────────────────────────────────────────
# 변경 이력 API
# ─────────────────────────────────────────────
def api_get_history(record_id):
    """이력의 변경 히스토리 조회"""
    try:
        with DBConnection() as conn:
            rows = conn.execute(
                "SELECT * FROM history WHERE record_id=? ORDER BY created_at DESC",
                (record_id,)
            ).fetchall()
            return [dict(r) for r in rows]
    except Exception as e:
        print(f"[오류] 변경 이력 조회 실패: {e}")
        return []

def add_history(record_id, username, action, old_value=None, new_value=None):
    """변경 이력 추가 헬퍼"""
    try:
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = get_db()
        conn.execute(
            "INSERT INTO history (record_id, username, action, old_value, new_value, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (record_id, username, action, old_value, new_value, now)
        )
        conn.commit()
        conn.close()
    except Exception as e:
        print(f"[오류] 변경 이력 추가 실패: {e}")

def api_get_systems():
    conn = get_db()
    rows = conn.execute("SELECT * FROM systems ORDER BY id").fetchall()
    conn.close()
    return [dict(r) for r in rows]

def api_add_system(data):
    name = data.get("name", "").strip()
    if not name:
        return {"error": "시스템 이름을 입력해주세요"}
    conn = get_db()
    try:
        conn.execute("INSERT INTO systems (name) VALUES (?)", (name,))
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        return {"error": "이미 존재하는 시스템입니다"}
    rows = conn.execute("SELECT * FROM systems ORDER BY id").fetchall()
    conn.close()
    return [dict(r) for r in rows]

def api_delete_system(data):
    sys_id = data.get("id")
    if not sys_id:
        return {"error": "id가 필요합니다"}
    conn = get_db()
    # records는 system_id에 종속, menus는 통합 테이블(시스템과 무관)이므로 삭제하지 않음
    conn.execute("DELETE FROM records WHERE system_id=?", (sys_id,))
    conn.execute("DELETE FROM systems WHERE id=?", (sys_id,))
    conn.commit()
    rows = conn.execute("SELECT * FROM systems ORDER BY id").fetchall()
    conn.close()
    return [dict(r) for r in rows]

def api_get_menus(system_id=None):
    conn = get_db()
    if system_id:
        rows = conn.execute("SELECT * FROM menus WHERE system_id=? ORDER BY name", (int(system_id),)).fetchall()
    else:
        rows = conn.execute("SELECT * FROM menus WHERE system_id=? ORDER BY name", (int(system_id),)).fetchall()
    conn.close()
    return [dict(r) for r in rows]

def api_add_menu(data):
    name = data.get("name", "").strip()
    system_id = data.get("system_id")
    if not system_id:
        return {"error": "system_id가 필요합니다"}
    if not name:
        return {"error": "메뉴 이름을 입력해주세요"}
    conn = get_db()
    try:
        conn.execute("INSERT INTO menus (system_id, name) VALUES (?, ?)", (int(system_id), name))
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        return {"error": "이미 존재하는 메뉴입니다"}
    conn.commit()
    rows = conn.execute("SELECT * FROM menus ORDER BY name").fetchall()
    conn.close()
    return [dict(r) for r in rows]

def api_delete_menu(data):
    menu_id = data.get("id") or data.get("menu_id")
    conn = get_db()
    # 삭제 전 소속 시스템 파악
    row = conn.execute("SELECT system_id FROM menus WHERE id=?", (menu_id,)).fetchone()
    system_id = row["system_id"] if row else None

    conn.execute("DELETE FROM records WHERE menu_id=?", (menu_id,))
    conn.execute("DELETE FROM menus WHERE id=?", (menu_id,))
    conn.commit()

    if system_id:
        rows = conn.execute("SELECT * FROM menus WHERE system_id=? ORDER BY name", (system_id,)).fetchall()
    else:
        rows = conn.execute("SELECT * FROM menus ORDER BY name").fetchall()
    conn.close()
    return [dict(r) for r in rows]


def api_get_records(system_id=None, menu_id=None, status=None, type_=None, sort_by=None, sort_dir='desc', search=None):
    """이력 목록 조회 (에러 처리 강화, LEFT JOIN으로 안정성 개선, 검색 기능 추가)"""
    try:
        with DBConnection() as conn:
            query = """
                SELECT r.*, s.name as system_name, m.name as menu_name
                FROM records r
                LEFT JOIN systems s ON r.system_id = s.id
                LEFT JOIN menus m ON r.menu_id = m.id
                WHERE 1=1
            """
            params = []
            if system_id:
                query += " AND r.system_id=?"
                params.append(int(system_id))
            if menu_id:
                query += " AND r.menu_id=?"
                params.append(int(menu_id))
            if status:
                query += " AND r.status=?"
                params.append(status)
            if type_:
                query += " AND r.type=?"
                params.append(type_)
            # 검색 기능 (제목, 내용, 이슈번호, 등록자)
            if search:
                query += " AND (r.title LIKE ? OR r.description LIKE ? OR r.issue_number LIKE ? OR r.created_by LIKE ?)"
                search_pattern = f"%{search}%"
                params.extend([search_pattern, search_pattern, search_pattern, search_pattern])
            # 정렬
            sort_whitelist = {
                'created_at':'r.created_at',
                'menu_name':'m.name',
                'type':'r.type',
                'title':'r.title',
                'priority':'r.priority',
                'status':'r.status',
                'created_by':'r.created_by',
                'action_by':'r.action_by'
            }
            col = sort_whitelist.get(sort_by or 'created_at', 'r.created_at')
            dir_ = 'ASC' if (sort_dir or '').lower() == 'asc' else 'DESC'
            query += f" ORDER BY {col} {dir_}"
            rows = conn.execute(query, params).fetchall()
            return [dict(r) for r in rows]
    except Exception as e:
        print(f"[오류] 이력 조회 실패: {e}")
        return []


# ─────────────────────────────────────────────
# EXCEL (템플릿/내려받기/업로드 마이그레이션)
# ─────────────────────────────────────────────
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

EXCEL_HEADERS = [
    "시스템", "메뉴", "유형", "제목", "내용", "재현절차",
    "상태", "우선순위", "등록일시", "등록자",
    "조치내용", "조치담당자"
]


CSV_MIME = "text/csv; charset=utf-8"

import csv

def csv_template_bytes() -> bytes:
    import io
    bio = io.StringIO()
    w = csv.writer(bio)
    w.writerow(EXCEL_HEADERS)
    w.writerow([
        "S-MLD", "EMBO사양", "오류", "예) 목록 정렬이 이상함", "예) 특정 조건에서 정렬이 반대로 보임", "1) 목록 진입 → 2) 정렬 클릭",
        "접수", "중", datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "honggildong",
        "", ""
    ])
    # Excel 호환: UTF-8 BOM
    return ("\ufeff" + bio.getvalue()).encode("utf-8")

def csv_export_bytes(records: list) -> bytes:
    import io
    bio = io.StringIO()
    w = csv.writer(bio)
    w.writerow(EXCEL_HEADERS)
    for r in records:
        w.writerow([
            r.get("system_name", ""),
            r.get("menu_name", ""),
            r.get("type", ""),
            r.get("title", ""),
            r.get("description", ""),
            r.get("reproduce_steps", ""),
            r.get("status", ""),
            r.get("priority", ""),
            r.get("created_at", ""),
            r.get("created_by", ""),
            r.get("action_taken", ""),
            r.get("action_by", ""),
        ])
    return ("\ufeff" + bio.getvalue()).encode("utf-8")

def csv_import(file_bytes: bytes, user: dict) -> dict:
    role = (user or {}).get("role", "")
    if role not in ("admin", "ADMIN"):
        return {"error": "엑셀/CSV 업로드(마이그레이션)는 관리자만 가능합니다."}

    import io
    imported = 0
    skipped = 0
    errors = []
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # utf-8-sig로 BOM 제거
    s = file_bytes.decode("utf-8-sig", errors="replace")
    reader = csv.reader(io.StringIO(s))
    rows = list(reader)
    if not rows:
        return {"error": "CSV가 비어있습니다"}

    header_row = [h.strip() for h in rows[0]]
    col_map = {h: i for i, h in enumerate(header_row) if h in EXCEL_HEADERS}

    missing = [h for h in ["시스템", "메뉴", "제목"] if h not in col_map]
    if missing:
        return {"error": "CSV 헤더가 올바르지 않습니다. 필수 헤더 누락: " + ", ".join(missing)}

    conn = get_db()
    try:
        for ridx, row in enumerate(rows[1:], start=2):
            def getv(key, default=""):
                i = col_map.get(key)
                if i is None or i >= len(row):
                    return default
                v = row[i]
                return v if v is not None else default

            sys_name = str(getv("시스템", "")).strip()
            menu_name = str(getv("메뉴", "")).strip()
            if not sys_name or not menu_name:
                skipped += 1
                continue

            title = str(getv("제목", "")).strip()
            if not title:
                skipped += 1
                continue

            type_ = str(getv("유형", "오류")).strip() or "오류"
            desc = str(getv("내용", "") or "").strip()
            repro = str(getv("재현절차", "") or "").strip()
            status = str(getv("상태", "접수") or "접수").strip()
            priority = str(getv("우선순위", "중") or "중").strip()

            created_by = str(getv("등록자", "") or "").strip()
            created_dt = _parse_dt(getv("등록일시", ""))
            created_at = created_dt.strftime("%Y-%m-%d %H:%M:%S") if created_dt else now

            action_taken = str(getv("조치내용", "") or "").strip()
            action_by = str(getv("조치담당자", "") or "").strip()

            # 시스템 upsert
            srow = conn.execute("SELECT id FROM systems WHERE name=?", (sys_name,)).fetchone()
            if not srow:
                conn.execute("INSERT INTO systems (name) VALUES (?)", (sys_name,))
                sys_id = conn.execute("SELECT id FROM systems WHERE name=?", (sys_name,)).fetchone()["id"]
            else:
                sys_id = srow["id"]

            # 메뉴 upsert (system별)
            mrow = conn.execute("SELECT id FROM menus WHERE system_id=? AND name=?", (sys_id, menu_name)).fetchone()
            if not mrow:
                conn.execute("INSERT INTO menus (system_id, name) VALUES (?, ?)", (sys_id, menu_name))
                menu_id = conn.execute("SELECT id FROM menus WHERE system_id=? AND name=?", (sys_id, menu_name)).fetchone()["id"]
            else:
                menu_id = mrow["id"]

            conn.execute(
                """
                INSERT INTO records (
                    system_id, menu_id, type, title, description, reproduce_steps,
                    status, priority, created_at, updated_at, image_data, created_by,
                    file_name, file_data, action_taken, action_by
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?, '', '', ?, ?)
                """,
                (
                    sys_id, menu_id, type_, title, desc, repro,
                    status, priority, created_at, now,
                    created_by, action_taken, action_by
                )
            )
            imported += 1

        conn.commit()

    except Exception as e:
        conn.rollback()
        return {"error": f"CSV 처리 중 오류: {e}"}
    finally:
        conn.close()

    return {"success": True, "imported": imported, "skipped": skipped, "errors": errors}
def _dt_to_str(v):
    if not v:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    # 이미 문자열이면 그대로
    return str(v).strip()

def _parse_dt(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v
    s = str(v).strip()
    if not s:
        return None
    # 허용 포맷: "YYYY-MM-DD HH:MM", "YYYY-MM-DD HH:MM:SS", "YYYY-MM-DD"
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(s, fmt)
            # 날짜만 있으면 00:00:00
            return dt
        except ValueError:
            continue
    return None

def excel_template_bytes() -> bytes:
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl이 설치되어 있지 않습니다")
    wb = Workbook()
    ws = wb.active
    ws.title = "Template"

    # 헤더
    ws.append(EXCEL_HEADERS)
    # 예시 1줄
    ws.append([
        "S-MLD", "EMBO사양", "오류", "예) 목록 정렬이 이상함", "예) 특정 조건에서 정렬이 반대로 보임", "1) 목록 진입 → 2) 정렬 클릭",
        "접수", "중", datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "honggildong",
        "", ""
    ])

    # 컬럼 너비
    widths = [14, 22, 10, 28, 36, 26, 16, 10, 20, 14, 30, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

def excel_export_bytes(records: list) -> bytes:
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl이 설치되어 있지 않습니다")
    wb = Workbook()
    ws = wb.active
    ws.title = "Records"

    ws.append(EXCEL_HEADERS)

    for r in records:
        ws.append([
            r.get("system_name",""),
            r.get("menu_name",""),
            r.get("type",""),
            r.get("title",""),
            r.get("description",""),
            r.get("reproduce_steps",""),
            r.get("status",""),
            r.get("priority",""),
            r.get("created_at",""),
            r.get("created_by",""),
            r.get("action_taken",""),
            r.get("action_by",""),
        ])

    # 기본 폭
    widths = [14, 22, 10, 28, 36, 26, 16, 10, 20, 14, 30, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

def excel_import(file_bytes: bytes, user: dict) -> dict:
    if not HAS_OPENPYXL:
        return {"error":"openpyxl이 설치되어 있지 않아 XLSX 업로드를 처리할 수 없습니다. CSV로 업로드하세요."}
    # 권한: admin만 허용 (마이그레이션)
    role = (user or {}).get("role","")
    if role not in ("admin","ADMIN"):
        return {"error": "엑셀 업로드(마이그레이션)는 관리자만 가능합니다."}

    wb = load_workbook(io.BytesIO(file_bytes))
    ws = wb.active

    # 헤더 매핑
    header_row = [str(c.value).strip() if c.value is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1))]
    col_map = {}
    for i, h in enumerate(header_row):
        if h in EXCEL_HEADERS:
            col_map[h] = i

    missing = [h for h in ["시스템","메뉴","제목"] if h not in col_map]
    if missing:
        return {"error": f"엑셀 헤더가 올바르지 않습니다. 필수 헤더 누락: {', '.join(missing)}"}

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    imported = 0
    skipped = 0
    errors = []

    conn = get_db()
    try:
        for ridx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            def getv(key, default=""):
                i = col_map.get(key)
                if i is None:
                    return default
                v = row[i].value
                return v if v is not None else default

            sys_name = str(getv("시스템","")).strip()
            menu_name = str(getv("메뉴","")).strip()
            if not sys_name or not menu_name:
                skipped += 1
                continue

            type_ = str(getv("유형","오류")).strip() or "오류"
            title = str(getv("제목","")).strip()
            if not title:
                skipped += 1
                continue

            desc = str(getv("내용","") or "").strip()
            repro = str(getv("재현절차","") or "").strip()
            status = str(getv("상태","접수") or "접수").strip()
            priority = str(getv("우선순위","중") or "중").strip()

            created_by = str(getv("등록자","") or "").strip()

            created_dt = _parse_dt(getv("등록일시",""))
            created_at = created_dt.strftime("%Y-%m-%d %H:%M:%S") if created_dt else now

            action_taken = str(getv("조치내용","") or "").strip()
            action_by = str(getv("조치담당자","") or "").strip()

            # 시스템 upsert
            srow = conn.execute("SELECT id FROM systems WHERE name=?", (sys_name,)).fetchone()
            if not srow:
                conn.execute("INSERT INTO systems (name) VALUES (?)", (sys_name,))
                sys_id = conn.execute("SELECT id FROM systems WHERE name=?", (sys_name,)).fetchone()["id"]
            else:
                sys_id = srow["id"]

            # 메뉴 upsert (system별)
            mrow = conn.execute("SELECT id FROM menus WHERE system_id=? AND name=?", (sys_id, menu_name)).fetchone()
            if not mrow:
                conn.execute("INSERT INTO menus (system_id, name) VALUES (?, ?)", (sys_id, menu_name))
                menu_id = conn.execute("SELECT id FROM menus WHERE system_id=? AND name=?", (sys_id, menu_name)).fetchone()["id"]
            else:
                menu_id = mrow["id"]

            conn.execute("""
                INSERT INTO records (
                    system_id, menu_id, type, title, description, reproduce_steps,
                    status, priority, created_at, updated_at,
                    created_by, action_taken, action_by
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                sys_id, menu_id, type_, title, desc, repro,
                status, priority, created_at, now,
                created_by, action_taken, action_by
            ))
            imported += 1

        conn.commit()
    except Exception as e:
        conn.rollback()
        return {"error": f"엑셀 처리 중 오류: {e}"}
    finally:
        conn.close()

    return {"success": True, "imported": imported, "skipped": skipped, "errors": errors}

def api_add_record(data, user=None):
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    created_at = data.get("created_at", now)
    conn = get_db()
    
    # 이슈 번호 자동 생성 (예: 2024-0001)
    year = datetime.now().strftime("%Y")
    last_issue = conn.execute("SELECT issue_number FROM records WHERE issue_number LIKE ? ORDER BY id DESC LIMIT 1", (f"{year}-%",)).fetchone()
    if last_issue and last_issue[0]:
        try:
            last_num = int(last_issue[0].split('-')[1])
            issue_number = f"{year}-{(last_num + 1):04d}"
        except:
            issue_number = f"{year}-0001"
    else:
        issue_number = f"{year}-0001"
    
    cursor = conn.execute("""
        INSERT INTO records (system_id, menu_id, type, title, description, reproduce_steps, status, priority, created_at, updated_at, image_data, created_by, file_name, file_data, issue_number)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        data.get("system_id"),
        data.get("menu_id"),
        data.get("type", "오류"),
        data.get("title", ""),
        data.get("description", ""),
        data.get("reproduce_steps", ""),
        data.get("status", "접수"),
        data.get("priority", "중"),
        created_at,
        now,
        data.get("image_data", ""),
        (user.get("full_name") if user else data.get("created_by", "")) or "",
        data.get("file_name", ""),
        data.get("file_data", ""),
        issue_number
    ))
    record_id = cursor.lastrowid
    conn.commit()
    conn.close()

    # 변경 이력 기록
    add_history(record_id, user.get("username") if user else "시스템", "이력 생성", None, data.get("title"))

    # 알림 생성 (개발자들에게)
    conn_temp = get_db()
    devs = conn_temp.execute("SELECT id FROM users WHERE role='dev' AND status='approved'").fetchall()
    conn_temp.close()
    dev_ids = [d['id'] for d in devs]
    if dev_ids:
        create_notification(
            record_id,
            'new_record',
            f'새 이력이 등록되었습니다: {data.get("title", "")[:30]}',
            dev_ids
        )

    return {"success": True}

def api_update_record(data, user=None):
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rec_id = data.get("id")
    if not rec_id:
        return {"error":"id가 필요합니다"}

    role = (user.get("role") if user else "") or ""
    if role == "user":
        role = "ax"

    touching_action = any(k in data for k in ["status","action_taken","action_image_data","action_file_name","action_file_data"])
    if touching_action and role not in ("admin","dev","ax","AX","DEV","ADMIN"):
        return {"error":"조치 담당자 권한이 필요합니다"}

    if ("action_taken" in data or "action_image_data" in data or "action_file_data" in data or "action_file_name" in data):
        if not data.get("status"):
            return {"error":"조치내용 저장 시 조치 상태를 반드시 선택해야 합니다"}

    # 개발사(dev) 권한 제약:
    #  - 상태는 접수/검토중(개발사)/완료(개발사)만 선택 가능
    #  - 완료(개발사) 저장 시 조치내용 필수
    if ("status" in data):
        new_status = (data.get("status") or "").strip()
        if role in ("dev","DEV"):
            if new_status not in ("접수","검토중(개발사)","완료(개발사)"):
                return {"error":"개발사 권한은 접수/검토중(개발사)/완료(개발사)만 선택 가능합니다"}
            if new_status == "완료(개발사)" and not (data.get("action_taken") or "").strip():
                return {"error":"완료(개발사) 처리 시 조치내용을 반드시 입력해야 합니다"}

    conn = get_db()

    # 상태 변경 시 알림을 위해 이전 상태 조회
    old_record = conn.execute("SELECT created_by, status FROM records WHERE id=?", (rec_id,)).fetchone()
    old_status = old_record['status'] if old_record else None

    fields = []
    params = []

    for key in ["title", "description", "status", "priority", "action_taken", "image_data", "type",
                "action_image_data", "action_file_name", "action_file_data"]:
        if key in data:
            fields.append(f"{key}=?")
            params.append(data[key])

    if touching_action and role in ("admin","dev","ax","AX","DEV","ADMIN"):
        fields.append("action_by=?")
        params.append(user.get("full_name") if user else "")

    if "created_at" in data:
        fields.append("created_at=?")
        params.append(data["created_at"])

    fields.append("updated_at=?")
    params.append(now)
    params.append(rec_id)

    if not fields:
        conn.close()
        return {"error":"변경할 값이 없습니다"}

    conn.execute(f"UPDATE records SET {','.join(fields)} WHERE id=?", params)
    conn.commit()
    conn.close()

    # 상태 변경 이력
    new_status = data.get('status')
    if old_status and new_status and old_status != new_status:
        add_history(rec_id, user.get("username") if user else "시스템", "상태 변경", old_status, new_status)

        # 상태 변경 시 등록자에게 알림
        if old_record:
            conn_temp = get_db()
            creator = conn_temp.execute("SELECT id FROM users WHERE username=?", (old_record['created_by'],)).fetchone()
            conn_temp.close()
            if creator:
                create_notification(
                    rec_id,
                    'status_changed',
                    f'이력 상태가 변경되었습니다: {old_status} → {new_status}',
                    [creator['id']]
                )

    return {"success": True}

def api_delete_record(data):
    conn = get_db()
    conn.execute("DELETE FROM records WHERE id=?", (data.get("id"),))
    conn.commit()
    conn.close()
    return {"success": True}

def api_dashboard():
    """대시보드 통계 데이터 반환 (에러 처리 강화)"""
    try:
        with DBConnection() as conn:
            systems = conn.execute("SELECT * FROM systems ORDER BY id").fetchall()
            result = []

            for s in systems:
                sid = s["id"]
                try:
                    total = conn.execute("SELECT COUNT(*) as cnt FROM records WHERE system_id=?", (sid,)).fetchone()["cnt"]
                    recv = conn.execute("SELECT COUNT(*) as cnt FROM records WHERE system_id=? AND status='접수'", (sid,)).fetchone()["cnt"]
                    review = conn.execute("SELECT COUNT(*) as cnt FROM records WHERE system_id=? AND status='검토중(개발사)'", (sid,)).fetchone()["cnt"]
                    done = conn.execute("SELECT COUNT(*) as cnt FROM records WHERE system_id=? AND status='완료(개발사)'", (sid,)).fetchone()["cnt"]
                    verify = conn.execute("SELECT COUNT(*) as cnt FROM records WHERE system_id=? AND status='검증완료(AX)'", (sid,)).fetchone()["cnt"]

                    # 완료율(대시보드): 완료(개발사)+검증완료(AX) / 전체
                    done_like = done + verify
                    rate = round((done_like / total) * 100, 1) if total else 0

                    # 최근 업데이트 5건 (시스템별) - LEFT JOIN으로 변경하여 안정성 강화
                    recent = conn.execute(
                        """SELECT r.id, r.title, r.status, r.priority, r.updated_at, m.name as menu_name
                           FROM records r
                           LEFT JOIN menus m ON r.menu_id=m.id
                           WHERE r.system_id=?
                           ORDER BY r.updated_at DESC, r.id DESC
                           LIMIT 5""",
                        (sid,)
                    ).fetchall()

                    result.append({
                        "system_id": sid,
                        "system_name": s["name"],
                        "total": total,
                        "recv": recv,
                        "review": review,
                        "done": done,
                        "verify": verify,
                        "rate": rate,
                        "recent": [dict(r) for r in recent]
                    })
                except Exception as e:
                    # 개별 시스템 처리 실패 시 빈 데이터로 대체
                    print(f"[경고] 시스템 {sid} 대시보드 처리 실패: {e}")
                    result.append({
                        "system_id": sid,
                        "system_name": s["name"],
                        "total": 0,
                        "recv": 0,
                        "review": 0,
                        "done": 0,
                        "verify": 0,
                        "rate": 0,
                        "recent": []
                    })

            return result
    except Exception as e:
        print(f"[오류] 대시보드 로드 실패: {e}")
        return []




# ─────────────────────────────────────────────
# AUTH API

# ─────────────────────────────────────────────
def api_signup(data):
    """회원가입 처리 (에러 처리 강화)"""
    try:
        username = (data.get("username") or "").strip()
        email = (data.get("email") or "").strip()
        full_name = (data.get("full_name") or "").strip()
        password = (data.get("password") or "")

        if not username or not password:
            return {"error": "아이디/비밀번호를 입력해주세요"}
        if len(password) < 6:
            return {"error": "비밀번호는 6자 이상으로 설정해주세요"}

        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        with DBConnection() as conn:
            try:
                conn.execute(
                    "INSERT INTO users (username, email, full_name, password_hash, role, status, created_at) VALUES (?, ?, ?, ?, 'ax', 'pending', ?)",
                    (username, email, full_name, hash_password(password), now)
                )
            except sqlite3.IntegrityError:
                return {"error": "이미 존재하는 아이디입니다"}

            return {"success": True, "message": "가입 신청이 완료되었습니다. 관리자 승인 후 로그인할 수 있습니다."}
    except Exception as e:
        print(f"[오류] 회원가입 실패: {e}")
        return {"error": "회원가입 처리 중 오류가 발생했습니다"}

def api_login(data):
    """로그인 처리 (에러 처리 강화)"""
    try:
        username = (data.get("username") or "").strip()
        password = (data.get("password") or "")

        if not username or not password:
            return {"error": "아이디/비밀번호를 입력해주세요"}

        with DBConnection() as conn:
            u = conn.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()

            if not u:
                return {"error": "아이디 또는 비밀번호가 올바르지 않습니다"}

            if not verify_password(password, u["password_hash"]):
                return {"error": "아이디 또는 비밀번호가 올바르지 않습니다"}

            if u["status"] != "approved":
                return {"error": "관리자 승인이 필요합니다 (상태: %s)" % u["status"]}

            sid = new_sid()
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            conn.execute("INSERT INTO sessions (sid, user_id, created_at) VALUES (?, ?, ?)", (sid, u["id"], now))

            role = (u["role"] or "ax").lower()
            if role == "user":
                role = "ax"

            return {"success": True, "sid": sid, "user": {"id": u["id"], "username": u["username"], "role": role}}
    except Exception as e:
        print(f"[오류] 로그인 실패: {e}")
        return {"error": "로그인 처리 중 오류가 발생했습니다"}

def api_logout(sid):
    # 세션(sid) 삭제
    if not sid:
        return {"success": True}
    conn = get_db()
    conn.execute("DELETE FROM sessions WHERE sid=?", (sid,))
    conn.commit()
    conn.close()
    return {"success": True}

def api_change_password(sid, data):
    user = api_me(sid).get("user")
    if not user:
        return {"error":"로그인이 필요합니다"}
    old_pw = data.get("old_password") or ""
    new_pw = data.get("new_password") or ""
    if len(new_pw) < 6:
        return {"error":"새 비밀번호는 6자 이상으로 설정해주세요"}
    conn = get_db()
    u = conn.execute("SELECT * FROM users WHERE id=?", (user["id"],)).fetchone()
    if not u or not verify_password(old_pw, u["password_hash"]):
        conn.close()
        return {"error":"기존 비밀번호가 올바르지 않습니다"}
    conn.execute("UPDATE users SET password_hash=? WHERE id=?", (hash_password(new_pw), user["id"]))
    conn.commit()
    conn.close()
    return {"success": True}
    conn = get_db()
    conn.execute("DELETE FROM sessions WHERE sid=?", (sid,))
    conn.commit()
    conn.close()
    return {"success": True}

def api_me(sid):
    """세션으로 사용자 정보 조회 (에러 처리 강화)"""
    if not sid:
        return {"user": None}

    try:
        with DBConnection() as conn:
            try:
                row = conn.execute(
                    "SELECT u.id, u.username, u.email, u.full_name, u.role, u.status "
                    "FROM sessions s JOIN users u ON s.user_id=u.id WHERE s.sid=?",
                    (sid,)
                ).fetchone()
            except sqlite3.OperationalError:
                # 구버전 DB(컬럼 없음) 호환
                row = conn.execute(
                    "SELECT u.id, u.username, u.role, u.status "
                    "FROM sessions s JOIN users u ON s.user_id=u.id WHERE s.sid=?",
                    (sid,)
                ).fetchone()
                if row:
                    row = dict(row)
                    row["email"] = ""
                    row["full_name"] = row.get("username", "")
                    return {"user": row}
                return {"user": None}

            if not row:
                return {"user": None}

            d = dict(row)
            d["email"] = d.get("email") or ""
            d["full_name"] = d.get("full_name") or d.get("username") or ""
            return {"user": d}
    except Exception as e:
        print(f"[오류] 사용자 정보 조회 실패: {e}")
        return {"user": None}

def api_admin_pending():
    conn = get_db()
    # 가입 신청 후 승인 대기(pending) 사용자 목록
    rows = conn.execute(
        "SELECT id, username, created_at, status, role FROM users "
        "WHERE status='pending' AND lower(username)!='admin' "
        "ORDER BY created_at"
    ).fetchall()
    conn.close()
    return [dict(r) for r in rows]


def api_admin_users():
    conn = get_db()
    rows = conn.execute("""
        SELECT id, username, role, status, created_at
        FROM users
        ORDER BY CASE role WHEN 'admin' THEN 0 WHEN 'dev' THEN 1 ELSE 2 END, created_at
    """).fetchall()
    conn.close()
    return [dict(r) for r in rows]

def api_admin_set_status(data, status):
    uid = data.get("user_id")
    if not uid:
        return {"error": "user_id가 필요합니다"}
    conn = get_db()
    conn.execute("UPDATE users SET status=? WHERE id=? AND role!='admin'", (status, uid))
    conn.commit()
    conn.close()
    return {"success": True}

def api_admin_set_role(data):
    uid = data.get("user_id")
    role = (data.get("role") or "").strip()
    if not uid or role not in ("admin","ax","dev"):
        return {"error":"user_id/role이 필요합니다"}
    conn = get_db()
    conn.execute("UPDATE users SET role=? WHERE id=?", (role, uid))
    conn.commit()
    conn.close()
    return {"success": True}


def api_admin_approve_user(data):
    # approve_user 호환용 래퍼
    uid = data.get("user_id") or data.get("id")
    if not uid:
        return {"error": "user_id가 필요합니다"}
    conn = get_db()
    conn.execute("UPDATE users SET status='approved' WHERE id=? AND lower(username)!='admin'", (uid,))
    conn.commit()
    conn.close()
    return {"success": True}

def api_admin_reject_user(data):
    # reject_user 호환용 래퍼
    uid = data.get("user_id") or data.get("id")
    if not uid:
        return {"error": "user_id가 필요합니다"}
    conn = get_db()
    conn.execute("UPDATE users SET status='rejected' WHERE id=? AND lower(username)!='admin'", (uid,))
    conn.commit()
    conn.close()
    return {"success": True}

def api_admin_logs():
    # (옵션) 간단 로그: 현재는 별도 로그 테이블이 없으므로 빈 리스트 반환
    return []

# ─────────────────────────────────────────────
# HTTP 서버 핸들러
# ─────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        try:
            print("[HTTP] %s - %s" % (self.address_string(), format%args))
        except Exception:
            pass

    # ── Cookie / Auth helpers ─────────────────
    def _get_sid(self):
        cookie = self.headers.get('Cookie', '')
        for part in cookie.split(';'):
            part = part.strip()
            if part.startswith('sid='):
                return part.split('=', 1)[1]
        return None

    def _set_cookie(self, sid: str):
        # HttpOnly로 JS 접근 차단. (SameSite=Lax)
        self.send_header('Set-Cookie', f"sid={sid}; Path=/; HttpOnly; SameSite=Lax")

    def _clear_cookie(self):
        self.send_header('Set-Cookie', "sid=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax")

    def _require_user(self):
        me = api_me(self._get_sid()).get("user")
        return me

    def _require_admin(self):
        me = self._require_user()
        if me and me.get("role") in ("ADMIN", "admin"):
            return me
        return None

    
    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        params = parse_qs(parsed.query)

        if path == "/" or path == "":
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(HTML_PAGE.encode("utf-8"))
            return

        # 공개 엔드포인트
        if path == "/api/auth/me":
            self.json_response(api_me(self._get_sid()))
            return

        # 아래부터는 로그인(승인된 사용자) 필요
        user = self._require_user()
        if not user:
            self.send_response(401)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.end_headers()
            self.wfile.write(json.dumps({"error":"로그인이 필요합니다"}, ensure_ascii=False).encode("utf-8"))
            return

        if path == "/api/systems":
            self.json_response(api_get_systems())
        elif path == "/api/menus":
            sys_id = int(params.get("system_id", [0])[0])
            self.json_response(api_get_menus(sys_id))
        elif path == "/api/records":
            sys_id = params.get("system_id", [None])[0]
            menu_id = params.get("menu_id", [None])[0]
            status = params.get("status", [None])[0]
            type_ = params.get("type", [None])[0]
            sort_by = params.get("sort_by", [None])[0]
            sort_dir = params.get("sort_dir", [None])[0] or 'desc'
            self.json_response(api_get_records(sys_id, menu_id, status, type_, sort_by, sort_dir))
        elif path == "/api/dashboard":
            self.json_response(api_dashboard())
        elif path == "/api/types":
            self.json_response(api_get_types())
        elif path == "/api/comments":
            record_id = params.get("record_id", [None])[0]
            if record_id:
                self.json_response(api_get_comments(int(record_id)))
            else:
                self.json_response([])

        elif path == "/api/notifications":
            self.json_response(api_get_notifications(user['id']))

        elif path == "/api/history":
            record_id = params.get("record_id", [None])[0]
            if record_id:
                self.json_response(api_get_history(int(record_id)))
            else:
                self.json_response([])

        elif path == "/api/excel/template":
            if HAS_OPENPYXL:
                xbytes = excel_template_bytes()
                self.send_response(200)
                self.send_header("Content-Type", EXCEL_MIME)
                self.send_header("Content-Disposition", 'attachment; filename="dx_history_template.xlsx"')
            else:
                xbytes = csv_template_bytes()
                self.send_response(200)
                self.send_header("Content-Type", CSV_MIME)
                self.send_header("Content-Disposition", 'attachment; filename="dx_history_template.csv"')
            self.end_headers()
            self.wfile.write(xbytes)
        elif path == "/api/excel/export":
            sys_id = params.get("system_id", [None])[0]
            menu_id = params.get("menu_id", [None])[0]
            status = params.get("status", [None])[0]
            type_ = params.get("type", [None])[0]
            sort_by = params.get("sort_by", [None])[0]
            sort_dir = params.get("sort_dir", [None])[0] or 'desc'
            rows = api_get_records(sys_id, menu_id, status, type_, sort_by, sort_dir)
            if HAS_OPENPYXL:
                xbytes = excel_export_bytes(rows)
                self.send_response(200)
                self.send_header("Content-Type", EXCEL_MIME)
                self.send_header("Content-Disposition", 'attachment; filename="dx_history_records.xlsx"')
            else:
                xbytes = csv_export_bytes(rows)
                self.send_response(200)
                self.send_header("Content-Type", CSV_MIME)
                self.send_header("Content-Disposition", 'attachment; filename="dx_history_records.csv"')
            self.end_headers()
            self.wfile.write(xbytes)
        elif path == "/api/admin/users":
            admin = self._require_admin()
            if not admin:
                self.send_response(403); self.end_headers(); return
            self.json_response(api_admin_users())
        elif path == "/api/admin/pending_users":

            admin = self._require_admin()
            if not admin:
                self.send_response(403); self.end_headers(); return
            self.json_response(api_admin_pending())
        else:
            self.send_response(404)
            self.end_headers()

    
    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body_raw = self.rfile.read(length).decode("utf-8") if length > 0 else "{}"
        try:
            body = json.loads(body_raw or "{}")
        except json.JSONDecodeError:
            body = {}
        parsed = urlparse(self.path)
        path = parsed.path

        # 공개 엔드포인트
        if path == "/api/auth/signup":
            self.json_response(api_signup(body))
            return

        if path == "/api/auth/login":
            res = api_login(body)
            if res.get("success") and res.get("sid"):
                sid = res["sid"]
                # sid는 쿠키로만 내려주고, 바디에서는 제거
                res.pop("sid", None)
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self._set_cookie(sid)
                self.end_headers()
                self.wfile.write(json.dumps(res, ensure_ascii=False).encode("utf-8"))
            else:
                self.json_response(res)
            return

        if path == "/api/auth/logout":
            api_logout(self._get_sid())
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self._clear_cookie()
            self.end_headers()
            self.wfile.write(json.dumps({"success": True}, ensure_ascii=False).encode("utf-8"))
            return

        # 아래부터는 로그인(승인된 사용자) 필요
        user = self._require_user()
        if not user:
            self.send_response(401)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.end_headers()
            self.wfile.write(json.dumps({"error":"로그인이 필요합니다"}, ensure_ascii=False).encode("utf-8"))
            return

        if path == "/api/systems/add":
            self.json_response(api_add_system(body))
        elif path == "/api/systems/delete":
            if user.get('role') != 'admin':
                self.json_response({'error':'권한이 없습니다 (ADMIN 전용)'}, status=403)
            else:
                self.json_response(api_delete_system(body))
        elif path == "/api/menus/add":
            self.json_response(api_add_menu(body))
        elif path == "/api/menus/delete":
            self.json_response(api_delete_menu(body))
        elif path == "/api/records/add":
            self.json_response(api_add_record(body, user=user))
        elif path == "/api/records/update":
            self.json_response(api_update_record(body, user=user))
        elif path == "/api/records/delete":
            self.json_response(api_delete_record(body))
        elif path == "/api/types/add":
            self.json_response(api_add_type(body))
        elif path == "/api/types/delete":
            self.json_response(api_delete_type(body))
        elif path == "/api/comments/add":
            self.json_response(api_add_comment(body, user))
        elif path == "/api/comments/delete":
            self.json_response(api_delete_comment(body, user))

        elif path == "/api/notifications/read":
            self.json_response(api_mark_notification_read(body, user['id']))
        elif path == "/api/notifications/mark_all_read":
            self.json_response(api_mark_all_read(user['id']))

        elif path == "/api/excel/import":
            # body: {file_name, file_data}  file_data can be dataURL or raw base64
            fd = body.get("file_data") or ""
            if not fd:
                self.json_response({"error":"file_data가 필요합니다"})
                return
            if "," in fd and fd.strip().startswith("data:"):
                fd = fd.split(",",1)[1]
            try:
                b = base64.b64decode(fd)
            except Exception:
                self.json_response({"error":"파일 데이터(base64) 해석에 실패했습니다"})
                return
            fname = (body.get("file_name") or "").lower()
            if fname.endswith(".csv") or (not HAS_OPENPYXL and not fname.endswith(".xlsx")):
                res = csv_import(b, user=user)
            else:
                res = excel_import(b, user=user)
            self.json_response(res)
        elif path == "/api/admin/approve_user":
            admin = self._require_admin()
            if not admin:
                self.send_response(403); self.end_headers(); return
            self.json_response(api_admin_approve_user(body))
        elif path == "/api/admin/reject_user":
            admin = self._require_admin()
            if not admin:
                self.send_response(403); self.end_headers(); return
            self.json_response(api_admin_reject_user(body))
        elif path == "/api/admin/users":
            admin = self._require_admin()
            if not admin:
                self.send_response(403); self.end_headers(); return
            self.json_response(api_admin_users())
        elif path == "/api/admin/set_status":
            admin = self._require_admin()
            if not admin:
                self.send_response(403); self.end_headers(); return
            status = body.get("status")
            self.json_response(api_admin_set_status(body, status))
        elif path == "/api/admin/set_role":
            admin = self._require_admin()
            if not admin:
                self.send_response(403); self.end_headers(); return
            self.json_response(api_admin_set_role(body))
        elif path == "/api/admin/logs":
            admin = self._require_admin()
            if not admin:
                self.send_response(403); self.end_headers(); return
            self.json_response(api_admin_logs())
        else:
            self.send_response(404)
            self.end_headers()

    def json_response(self, data):
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.end_headers()
        self.wfile.write(json.dumps(data, ensure_ascii=False).encode("utf-8"))

# ─────────────────────────────────────────────
# HTML / CSS / JS (단일 파일)
# ─────────────────────────────────────────────
HTML_PAGE = r"""
<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>운영 이력관리 시스템</title>
<style>
/* ── 기본 리셋 ── */
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

/* ── CSS 변수 (One Dark Pro 테마) ── */
:root {
  --bg-primary: #282c34;
  --bg-secondary: #21252b;
  --bg-card: #2c313a;
  --bg-hover: #2e3440;
  --bg-input: #1e2127;
  --text-primary: #abb2bf;
  --text-secondary: #5c6370;
  --text-muted: #4b5263;
  --border: #3e4451;
  --accent: #61afef;
  --accent-hover: #528bcc;
  --status-progress: #61afef;
  --status-done: #98c379;
  --status-hold: #5c6370;
  --priority-high: #e06c75;
  --priority-mid: #e5c07b;
  --priority-low: #56b6c2;
  --shadow: 0 4px 24px rgba(0,0,0,0.5);
  --radius: 10px;
  --transition: 0.2s ease;
}

/* ── 라이트 테마 ── */
body.light-theme {
  --bg-primary: #f0f2f5;
  --bg-secondary: #ffffff;
  --bg-card: #ffffff;
  --bg-hover: #f0f1f5;
  --bg-input: #f5f6f8;
  --text-primary: #1a1d27;
  --text-secondary: #5a5f70;
  --text-muted: #9a9eb5;
  --border: #e2e4eb;
  --accent: #4a7ef5;
  --accent-hover: #3a6de0;
  --shadow: 0 2px 16px rgba(0,0,0,0.08);
}

/* ── 기본 스타일 ── */
body {
  font-family: 'Segoe UI', 'Malgun Gothic', sans-serif;
  background: var(--bg-primary);
  color: var(--text-primary);
  min-height: 100vh;
  transition: background 0.3s, color 0.3s;
  font-size: 14px;
  line-height: 1.5;
}

/* ── 레이아웃 ── */
.layout { display: flex; min-height: 100vh; }

/* ── 사이드바 ── */
.sidebar {
  width: 240px;
  min-width: 240px;
  background: var(--bg-secondary);
  border-right: 1px solid var(--border);
  display: flex;
  flex-direction: column;
  position: fixed;
  top: 0; left: 0; bottom: 0;
  z-index: 100;
  overflow-y: auto;
  transition: background 0.3s, border-color 0.3s;
}

.sidebar-header {
  padding: 22px 18px 14px;
  border-bottom: 1px solid var(--border);
}

.sidebar-header h1 { font-size: 16px; font-weight: 700; color: var(--text-primary); }
.sidebar-header p { font-size: 11px; color: var(--text-muted); margin-top: 3px; }

/* ── 시스템 탭 ── */
.sidebar-section { padding: 10px 12px 4px; }

.sidebar-section-title {
  font-size: 10px; font-weight: 600;
  color: var(--text-muted);
  text-transform: uppercase;
  letter-spacing: 0.8px;
  padding: 0 4px; margin-bottom: 4px;
}

.system-tab {
  display: flex; align-items: center; gap: 8px;
  padding: 7px 10px; border-radius: 7px;
  cursor: pointer; transition: background var(--transition);
}

.system-tab:hover { background: var(--bg-hover); }
.system-tab.active { background: var(--bg-hover); }

.system-tab .sys-icon {
  width: 26px; height: 26px;
  background: var(--accent); border-radius: 6px;
  display: flex; align-items: center; justify-content: center;
  font-size: 11px; font-weight: 700; color: #fff; flex-shrink: 0;
}

.system-tab .sys-name { font-size: 13px; font-weight: 600; color: var(--text-primary); flex: 1; }

.system-tab .sys-delete {
  display: none; background: none; border: none;
  color: var(--text-muted); cursor: pointer; font-size: 16px; padding: 0 2px; border-radius: 4px;
}

.system-tab:hover .sys-delete { display: flex; }
.system-tab .sys-delete:hover { color: #ff6b6b; }

/* ── 메뉴 리스트 ── */
.menu-list { padding: 2px 0 4px 28px; }

.menu-item {
  display: flex; align-items: center; gap: 6px;
  padding: 5px 8px; border-radius: 6px; cursor: pointer;
  transition: background var(--transition);
  font-size: 12px; color: var(--text-secondary);
}

.menu-item:hover { background: var(--bg-hover); color: var(--text-primary); }
.menu-item.active { background: var(--bg-hover); color: var(--accent); font-weight: 600; }

.menu-item .menu-dot {
  width: 5px; height: 5px; border-radius: 50%;
  background: var(--border); flex-shrink: 0;
}

.menu-item.active .menu-dot { background: var(--accent); }
.menu-item .menu-name { flex: 1; }

.menu-item .menu-cnt {
  font-size: 10px; color: var(--text-muted);
  background: var(--bg-input); padding: 1px 6px; border-radius: 8px;
}

.menu-item .menu-delete {
  display: none; background: none; border: none;
  color: var(--text-muted); cursor: pointer; font-size: 13px;
}

.menu-item:hover .menu-delete { display: flex; }
.menu-item .menu-delete:hover { color: #ff6b6b; }

/* ── 사이드바 하단 ── */
.sidebar-bottom {
  margin-top: auto; padding: 12px 14px;
  border-top: 1px solid var(--border);
  display: flex; flex-direction: column; gap: 8px;
}

.add-btn {
  display: flex; align-items: center; gap: 6px;
  background: none; border: 1px dashed var(--border);
  color: var(--text-muted); padding: 7px 10px; border-radius: 7px;
  cursor: pointer; font-size: 12px; transition: all var(--transition);
  width: 100%; text-align: left;
}

.add-btn:hover { border-color: var(--accent); color: var(--accent); }

/* ── 메인 콘텐츠 ── */
.main { margin-left: 240px; flex: 1; min-height: 100vh; display: flex; flex-direction: column; }

/* ── 탑바 ── */
.topbar {
  background: var(--bg-secondary);
  border-bottom: 1px solid var(--border);
  padding: 10px 28px;
  display: flex; align-items: center; justify-content: space-between;
  position: sticky; top: 0; z-index: 50;
  transition: background 0.3s, border-color 0.3s;
}

.topbar-left { display: flex; align-items: center; gap: 12px; }

.breadcrumb { font-size: 13px; color: var(--text-muted); }
.breadcrumb .sep { margin: 0 5px; color: var(--text-muted); }
.breadcrumb .cur { color: var(--text-primary); font-weight: 600; }

.topbar-right { display: flex; align-items: center; gap: 16px; }

/* ── 테마 토글 ── */
.theme-toggle { display: flex; align-items: center; gap: 8px; cursor: pointer; }

.toggle-track {
  width: 40px; height: 22px; background: var(--bg-input);
  border: 1px solid var(--border); border-radius: 11px;
  position: relative; transition: background 0.3s;
}

.toggle-thumb {
  width: 16px; height: 16px; background: var(--accent);
  border-radius: 50%; position: absolute; top: 2px; left: 2px;
  transition: left 0.3s;
}

body.light-theme .toggle-thumb { left: 21px; }

.toggle-label { font-size: 12px; color: var(--text-muted); }

/* ── 등록 버튼 ── */
.reg-btn {
  background: var(--accent); color: #fff; border: none;
  padding: 8px 18px; border-radius: 7px;
  font-size: 13px; font-weight: 600; cursor: pointer;
  transition: background var(--transition);
  display: flex; align-items: center; gap: 5px;
}

.reg-btn:hover { background: var(--accent-hover); }

/* ── 콘텐츠 탭 ── */
.content-tabs { display: flex; gap: 4px; padding: 14px 28px 0; background: var(--bg-primary); transition: background 0.3s; }

.ctab {
  padding: 8px 18px; border-radius: 7px 7px 0 0;
  border: 1px solid transparent; border-bottom: none;
  background: transparent; color: var(--text-muted);
  font-size: 13px; font-weight: 600; cursor: pointer;
  transition: all var(--transition);
}

.ctab:hover { color: var(--text-primary); }

.ctab.active {
  background: var(--bg-secondary); color: var(--text-primary);
  border-color: var(--border);
}

/* ── 콘텐츠 영역 ── */
.content-area { flex: 1; padding: 0 28px 28px; background: var(--bg-primary); transition: background 0.3s; }

.panel {
  background: var(--bg-secondary); border: 1px solid var(--border);
  border-radius: 0 var(--radius) var(--radius) var(--radius);
  padding: 22px; min-height: 400px;
  transition: background 0.3s, border-color 0.3s;
}

/* ── 필터 바 ── */
.filter-bar { display: flex; gap: 10px; margin-bottom: 18px; flex-wrap: wrap; align-items: center; }

.filter-bar select {
  background: var(--bg-input); border: 1px solid var(--border);
  color: var(--text-primary); padding: 6px 10px; border-radius: 6px;
  font-size: 12px; cursor: pointer; outline: none;
  transition: border-color var(--transition);
}

.filter-bar select:focus { border-color: var(--accent); }

/* ── 이력 테이블 ── */
.record-table { width: 100%; border-collapse: collapse; }

.record-table th {
  text-align: left; font-size: 11px; font-weight: 600;
  color: var(--text-muted); text-transform: uppercase;
  letter-spacing: 0.5px; padding: 8px 12px;
  border-bottom: 2px solid var(--border); white-space: nowrap;
}

.record-table td {
  padding: 11px 12px; border-bottom: 1px solid var(--border);
  font-size: 13px; color: var(--text-primary); vertical-align: middle;
}

.record-table tr:last-child td { border-bottom: none; }
.record-table tr.rec-row { cursor: pointer; transition: background var(--transition); }
.record-table tr.rec-row:hover { background: var(--bg-hover); }

/* ── 배지 ── */
.badge {
  display: inline-block; padding: 3px 10px; border-radius: 12px;
  font-size: 11px; font-weight: 600; white-space: nowrap;
}

.badge-progress { background: rgba(91,140,255,0.13); color: var(--status-progress); }
.badge-done { background: rgba(76,175,122,0.13); color: var(--status-done); }
.badge-hold { background: rgba(122,127,142,0.15); color: var(--status-hold); }
.badge-type { background: rgba(91,140,255,0.1); color: var(--accent); }

/* ── 우선순위 ── */
.pri-high { color: var(--priority-high); font-weight: 700; }
.pri-mid { color: var(--priority-mid); font-weight: 700; }
.pri-low { color: var(--priority-low); font-weight: 700; }

/* ── 빈 상태 ── */
.empty-state { text-align: center; padding: 70px 20px; color: var(--text-muted); }
.empty-state .empty-icon { font-size: 40px; margin-bottom: 12px; }
.empty-state p { font-size: 14px; }

/* ── 대시보드 ── */
.dash-summary {
  display: grid;
  grid-template-columns: repeat(5, 1fr);
  gap: 12px; margin-bottom: 24px;
}

.dash-summary-card {
  background: var(--bg-card); border: 1px solid var(--border);
  border-radius: var(--radius); padding: 16px; text-align: center;
  transition: background 0.3s, border-color 0.3s;
}

.dash-summary-card .ds-num { font-size: 28px; font-weight: 800; }
.dash-summary-card .ds-label { font-size: 11px; color: var(--text-muted); margin-top: 2px; }

.dash-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(300px, 1fr));
  gap: 16px;
}

.dash-card {
  background: var(--bg-card); border: 1px solid var(--border);
  border-radius: var(--radius); padding: 18px;
  transition: background 0.3s, border-color 0.3s;
}

.dash-card-header {
  display: flex; align-items: center; justify-content: space-between;
  margin-bottom: 12px;
}

.dash-card-header h3 { font-size: 15px; font-weight: 700; color: var(--text-primary); }

.dash-rate { font-size: 22px; font-weight: 800; color: var(--accent); }
.dash-rate span { font-size: 13px; font-weight: 500; color: var(--text-muted); }

/* ── 진행률 바 ── */
.prog-bar-wrap {
  height: 8px; background: var(--bg-input);
  border-radius: 4px; overflow: hidden; margin-bottom: 10px;
}

.prog-bar {
  height: 100%; border-radius: 4px;
  background: var(--status-done); transition: width 0.6s ease;
}

/* ── 메뉴별 행 ── */
.dash-menu-row { display: flex; align-items: center; padding: 4px 0; gap: 10px; font-size: 12px; }
.dash-menu-row .dm-name { flex: 1; color: var(--text-secondary); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.dash-menu-row .dm-bar-wrap { flex: 0 0 100px; height: 6px; background: var(--bg-input); border-radius: 3px; overflow: hidden; }
.dash-menu-row .dm-bar { height: 100%; background: var(--status-done); border-radius: 3px; transition: width 0.5s ease; }
.dash-menu-row .dm-rate { flex: 0 0 36px; text-align: right; color: var(--text-muted); font-weight: 600; font-size: 11px; }

/* ── 모달 ── */
.modal-overlay {
  display: none; position: fixed; inset: 0;
  background: rgba(0,0,0,0.5); z-index: 500;
  align-items: center; justify-content: center;
}

.modal-overlay.show { display: flex; }

.modal {
  background: var(--bg-secondary); border: 1px solid var(--border);
  border-radius: 12px; width: 520px; max-width: 95vw;
  max-height: 85vh; overflow-y: auto;
  box-shadow: var(--shadow);
  transition: background 0.3s, border-color 0.3s;
}

.modal-header {
  display: flex; align-items: center; justify-content: space-between;
  padding: 18px 22px 12px; border-bottom: 1px solid var(--border);
}

.modal-header h2 { font-size: 16px; font-weight: 700; color: var(--text-primary); }

.modal-close {
  background: none; border: none; color: var(--text-muted);
  font-size: 22px; cursor: pointer; padding: 0 6px; border-radius: 4px;
}

.modal-close:hover { color: var(--text-primary); background: var(--bg-hover); }

.modal-body { padding: 18px 22px 22px; }

/* ── 폼 ── */
.form-row { margin-bottom: 14px; }
.form-row label { display: block; font-size: 12px; font-weight: 600; color: var(--text-secondary); margin-bottom: 5px; }

.form-row input,
.form-row select,
.form-row textarea {
  width: 100%; background: var(--bg-input);
  border: 1px solid var(--border); color: var(--text-primary);
  padding: 8px 10px; border-radius: 6px; font-size: 13px;
  font-family: inherit; outline: none;
  transition: border-color var(--transition);
}

.form-row input:focus,
.form-row select:focus,
.form-row textarea:focus { border-color: var(--accent); }

.form-row textarea { resize: vertical; min-height: 60px; }
.form-row input[type="date"] { cursor: pointer; }

.form-row-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }

/* ── 사진 첨부 ── */
.upload-area {
  border: 1.5px dashed var(--border); border-radius: 8px;
  padding: 18px; text-align: center; cursor: pointer;
  transition: border-color var(--transition), background var(--transition);
  color: var(--text-muted); font-size: 13px; position: relative;
}

.upload-area:hover { border-color: var(--accent); background: var(--bg-hover); }
.upload-area input[type="file"] { position: absolute; inset: 0; opacity: 0; cursor: pointer; }
.upload-area .upload-icon { font-size: 22px; margin-bottom: 4px; }

.upload-preview { margin-top: 10px; position: relative; display: inline-block; }

.upload-preview img {
  max-width: 100%; max-height: 140px;
  border-radius: 6px; border: 1px solid var(--border);
}

.upload-preview .img-remove {
  position: absolute; top: 4px; right: 4px;
  background: rgba(0,0,0,0.6); color: #fff; border: none;
  width: 22px; height: 22px; border-radius: 50%;
  cursor: pointer; font-size: 14px;
  display: flex; align-items: center; justify-content: center;
}

/* ── 폼 버튼 ── */
.form-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 18px; }

.btn {
  padding: 8px 18px; border-radius: 6px;
  font-size: 13px; font-weight: 600; cursor: pointer;
  border: none; transition: background var(--transition);
}

.btn-primary { background: var(--accent); color: #fff; }
.btn-primary:hover { background: var(--accent-hover); }

.btn-secondary { background: var(--bg-hover); color: var(--text-primary); }
.btn-secondary:hover { background: var(--border); }

.btn-danger { background: rgba(255,107,107,0.13); color: #ff6b6b; }
.btn-danger:hover { background: rgba(255,107,107,0.28); }

/* ── 상세 모달 ── */
.detail-section { margin-bottom: 14px; }
.detail-section label { font-size: 10px; font-weight: 600; color: var(--text-muted); text-transform: uppercase; letter-spacing: 0.6px; display: block; margin-bottom: 4px; }
.detail-section .dval { font-size: 14px; color: var(--text-primary); }
.detail-section .dval-sub { font-size: 13px; color: var(--text-secondary); white-space: pre-wrap; }

.detail-actions { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 6px; }

.detail-img { max-width: 100%; max-height: 200px; border-radius: 6px; border: 1px solid var(--border); margin-top: 6px; }

/* ── 구분선 ── */
.divider { height: 1px; background: var(--border); margin: 16px 0; }

/* ── 스크롤바 ── */
::-webkit-scrollbar { width: 6px; }
::-webkit-scrollbar-track { background: transparent; }
::-webkit-scrollbar-thumb { background: var(--border); border-radius: 3px; }
::-webkit-scrollbar-thumb:hover { background: var(--text-muted); }

/* ── 반응형 (작은 화면) ── */

@media (max-width: 1100px) {
  .dash-summary { grid-template-columns: repeat(3, 1fr); }
}

@media (max-width: 700px) {
  .dash-summary { grid-template-columns: repeat(2, 1fr); }
}

/* ── 정렬 가능한 헤더 ── */
.record-table th.sortable { cursor: pointer; user-select: none; }
.record-table th.sortable:hover { color: var(--text-primary); }

/* ── 조치 상태 버튼(상세) ── */
.req{color:#ff6b6b;font-weight:900;margin-left:4px;}
.status-pick-compact .status-btn{min-width:auto;padding:6px 10px;border-radius:8px;font-size:12px;}
.status-btn {
  background: var(--bg-hover);
  color: var(--text-primary);
  border: 1px solid var(--border);
  padding: 8px 14px;
  border-radius: 8px;
  font-size: 13px;
  font-weight: 700;
  cursor: pointer;
  transition: all var(--transition);
  min-width: 120px;
}
.status-btn:hover { border-color: var(--accent); transform: translateY(-1px); }
.status-btn.active[data-status="진행중"] { background: rgba(91,140,255,0.14); border-color: rgba(91,140,255,0.6); }
.status-btn.active[data-status="완료"] { background: rgba(76,175,122,0.16); border-color: rgba(76,175,122,0.55); }

</style>
</head>
<body>

<!-- ── 로그인 오버레이 ── -->
<div class="modal-overlay show" id="auth-overlay" style="display:flex;">
  <div class="modal" style="width:420px;">
    <div class="modal-header">
      <h2 id="auth-title">로그인</h2>
      <button class="modal-close" onclick="/* no-op */"> </button>
    </div>
    <div class="modal-body">
      <div class="form-row">
        <label>아이디</label>
        <input type="text" id="auth-username" placeholder="예: honggildong" onkeypress="if(event.key==='Enter') submitAuth()">
      </div>
      <div class="form-row">
        <label>비밀번호</label>
        <input type="password" id="auth-password" placeholder="6자 이상" onkeypress="if(event.key==='Enter') submitAuth()">
      </div>

      <div class="form-row" id="auth-extra-name" style="display:none;">
        <label>이름</label>
        <input type="text" id="auth-fullname" placeholder="예: 홍길동">
      </div>
      <div class="form-row" id="auth-extra-email" style="display:none;">
        <label>이메일</label>
        <input type="email" id="auth-email" placeholder="예: hong@company.com">
      </div>

      <div class="form-actions" style="justify-content:space-between;">
        <button class="btn btn-secondary" onclick="switchAuthMode()">가입 신청</button>
        <button class="btn btn-primary" onclick="submitAuth()">로그인</button>
      </div>
      <div style="margin-top:10px;color:var(--text-muted);font-size:12px;line-height:1.4;">
        • 가입 신청 후 관리자가 승인하면 로그인 가능합니다.<br>
        • 기본 관리자: <b>admin</b> / <b>admin123!</b> (운영 전 반드시 변경 권장)
      </div>
      <div id="auth-msg" style="margin-top:10px;color:var(--priority-mid);font-size:12px;"></div>
    </div>
  </div>
</div>

<!-- ── 레이아웃 ── -->
<div class="layout" id="app-layout" style="display:none;">

  <!-- ── 사이드바 ── -->
  <aside class="sidebar">
    <div class="sidebar-header">
      <h1 id="app-title">⚙ DX시스템 개선 이력 관리</h1>
      <p>오류 · 기능개선 추적 시스템</p>
    </div>
    <div id="sidebar-systems"></div>
    <div class="sidebar-bottom">
      <button class="add-btn" onclick="openAddSystem()">＋ 시스템 추가</button>
      <button class="add-btn" id="btn-add-menu" onclick="openAddMenu()">＋ 메뉴 추가</button>
    </div>
  </aside>

  <!-- ── 메인 ── -->
  <div class="main">
    <!-- 탑바 -->
    <header class="topbar">
      <div class="topbar-left">
        <div class="breadcrumb" id="breadcrumb"><span class="cur">대시보드</span></div>
      </div>
      <div class="topbar-right">
        <div class="theme-toggle" onclick="toggleTheme()">
          <span class="toggle-label" id="theme-label">🌙 다크</span>
          <div class="toggle-track"><div class="toggle-thumb"></div></div>
        </div>
        <div class="notif-icon" onclick="toggleNotifications()" style="position:relative;cursor:pointer;font-size:20px;">
          🔔
          <span id="notif-badge" style="display:none;position:absolute;top:-5px;right:-5px;background:#e06c75;color:#fff;border-radius:50%;width:18px;height:18px;font-size:10px;align-items:center;justify-content:center;font-weight:bold;">0</span>
        </div>
        <div style="display:flex;align-items:center;gap:8px;">
          <button class="btn btn-secondary" style="padding:6px 10px;" onclick="openAccount()" id="user-label"></button>
          <button class="btn btn-secondary" id="btn-admin" style="display:none;padding:6px 10px;" onclick="openAdmin()">관리</button>
          <button class="btn btn-secondary" style="padding:6px 10px;" onclick="logout()">로그아웃</button>
        </div>
        <button class="btn btn-secondary" style="padding:6px 10px;" onclick="openMasterData()">기준정보</button>
        <button class="reg-btn" onclick="openRegister()">＋ 등록</button>
      </div>

      <!-- 알림 패널 -->
      <div id="notif-panel" style="display:none;position:absolute;top:50px;right:20px;width:350px;max-height:400px;background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;box-shadow:var(--shadow);overflow-y:auto;z-index:1000;">
        <div style="padding:12px;border-bottom:1px solid var(--border);display:flex;justify-content:space-between;align-items:center;">
          <span style="font-weight:bold;color:var(--text-primary);">알림</span>
          <button onclick="markAllRead()" style="background:none;border:none;color:var(--accent);cursor:pointer;font-size:12px;">모두 읽음</button>
        </div>
        <div id="notif-list"></div>
      </div>
    </header>

    <!-- 탭 -->
    <div class="content-tabs">
      <button class="ctab active" id="tab-dash" onclick="switchTab('dash')">📊 대시보드</button>
      <button class="ctab" id="tab-list" onclick="switchTab('list')">📋 목록</button>
    </div>

    <!-- 콘텐츠 -->
    <div class="content-area">
      <div class="panel">
        <div id="view-dash"></div>
        <div id="view-list" style="display:none;"></div>
      </div>
    </div>
  </div>
</div>

<!-- ──────────────────── 모달들 ──────────────────── -->

<!-- 등록 모달 -->
<div class="modal-overlay" id="modal-register">
  <div class="modal">
    <div class="modal-header">
      <h2>새 항목 등록</h2>
      <button class="modal-close" onclick="closeModal('modal-register')">×</button>
    </div>
    <div class="modal-body">
      <div class="form-row-2">
        <div class="form-row">
          <label>시스템</label>
          <select id="reg-system" onchange="onRegSystemChange()"></select>
        </div>
        <div class="form-row">
          <label>메뉴</label>
          <select id="reg-menu"></select>
        </div>
      </div>
      <div class="form-row-2">
        <div class="form-row">
          <label>유형</label>
          <select id="reg-type">
            <option value="오류">오류</option>
            <option value="기능 추가">기능 추가</option>
            <option value="기타">기타</option>
          </select>
        </div>
        <div class="form-row">
          <label>우선순위</label>
          <select id="reg-priority">
            <option value="높음">🔴 높음</option>
            <option value="중" selected>🟡 중</option>
            <option value="낮음">🔵 낮음</option>
          </select>
        </div>
      </div>
      <div class="form-row">
        <label>제목</label>
        <input type="text" id="reg-title" placeholder="간결하게 작성해주세요">
      </div>
      <div class="form-row">
        <label>내용 (선택)</label>
        <textarea id="reg-desc" placeholder="상세 내용을 작성하세요..."></textarea>
      </div>

      <div class="form-row">
        <label>재현절차</label>
        <textarea id="reg-repro" placeholder="※ 문제/오류/개선사항을 어떻게 재현할 수 있는지 단계별로 작성하세요.&#10;예) 1) 메뉴 A 진입 → 2) 버튼 B 클릭 → 3) 팝업에서 C 입력 → 4) 저장 → 5) 오류 발생"></textarea>
      </div>
<div class="form-row">
        <label>날짜</label>
        <input type="datetime-local" id="reg-date">
      </div>
      
<div class="form-row">
  <label>첨부 이미지 (선택)</label>
  <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;">
    <button class="btn btn-secondary" type="button" onclick="openImageEditor()">🖼️ 이미지 편집(붙여넣기/마킹)</button>

    <label class="btn btn-secondary" style="padding:6px 12px;cursor:pointer;">
      📎 파일 업로드
      <input type="file" id="reg-file" style="display:none;" onchange="onRegFileChange(this.files[0])">
    </label>

    <span style="color:var(--text-muted);font-size:12px;">캡쳐 후 <b>Ctrl+V</b>로 붙여넣기 가능 · 도형/텍스트/화살표/체크 지원 · <b>Ctrl+Z</b> Undo</span>
  </div>

  <input type="hidden" id="reg-image-data" value="">
  <input type="hidden" id="reg-file-name" value="">
  <input type="hidden" id="reg-file-data" value="">

  <div id="reg-image-preview" style="margin-top:10px;display:none;">
    <img id="reg-image-preview-img" src="" alt="preview" style="max-width:100%;max-height:180px;border-radius:8px;border:1px solid var(--border);background:#fff;cursor:zoom-in;" onclick="openImageViewer(document.getElementById('reg-image-preview-img').src)">
  </div>

  <div id="reg-file-preview" style="margin-top:10px;display:none;color:var(--text-muted);font-size:12px;">
    📎 <span id="reg-file-preview-name"></span>
    <button class="btn btn-secondary" type="button" style="padding:4px 10px;margin-left:8px;" onclick="downloadRegFile()">다운로드</button>
  </div>
</div>

<div class="form-actions">
        <button class="btn btn-secondary" onclick="closeModal('modal-register')">취소</button>
        <button class="btn btn-primary" onclick="submitRegister()">등록</button>
      </div>
    </div>
  </div>
</div>

<!-- 상세 모달 -->
<div class="modal-overlay" id="modal-detail">
  <div class="modal" style="width:1100px;max-width:98vw;">
    <div class="modal-header">
      <h2>항목 상세</h2>
      <button class="modal-close" onclick="closeModal('modal-detail')">×</button>
    </div>
    <div class="modal-body" id="modal-detail-body"></div>
  </div>
</div>

<!-- 이미지 확대 보기 모달 -->
<div class="modal-overlay" id="modal-imgview">
  <div class="modal" style="width:1100px;max-width:98vw;background:transparent;border:none;box-shadow:none;">
    <div style="display:flex;justify-content:flex-end;margin-bottom:8px;">
      <button class="btn btn-secondary" style="padding:6px 10px;" onclick="closeImageViewer()">닫기</button>
    </div>
    <div style="background:var(--bg-secondary);border:1px solid var(--border);border-radius:12px;overflow:hidden;">
      <img id="imgview-img" src="" alt="view" style="width:100%;height:auto;display:block;max-height:85vh;object-fit:contain;background:#fff;">
    </div>
  </div>
</div>

<!-- 시스템 추가 모달 -->
<div class="modal-overlay" id="modal-add-system">
  <div class="modal" style="width:380px;">
    <div class="modal-header">
      <h2>시스템 추가</h2>
      <button class="modal-close" onclick="closeModal('modal-add-system')">×</button>
    </div>
    <div class="modal-body">
      <div class="form-row">
        <label>시스템 이름</label>
        <input type="text" id="input-sys-name" placeholder="예: S-LAB">
      </div>
      <div class="form-actions">
        <button class="btn btn-secondary" onclick="closeModal('modal-add-system')">취소</button>
        <button class="btn btn-primary" onclick="submitAddSystem()">추가</button>
      </div>
    </div>
  </div>
</div>

<!-- 메뉴 추가 모달 -->
<div class="modal-overlay" id="modal-add-menu">
  <div class="modal" style="width:380px;">
    <div class="modal-header">
      <h2>메뉴 추가</h2>
      <button class="modal-close" onclick="closeModal('modal-add-menu')">×</button>
    </div>
    <div class="modal-body">
      <div class="form-row">
        <label>시스템</label>
        <select id="add-menu-system"></select>
      </div>
      <div class="form-row">
        <label>메뉴 이름</label>
        <input type="text" id="input-menu-name" placeholder="새 메뉴명">
      </div>
      <div class="form-actions">
        <button class="btn btn-secondary" onclick="closeModal('modal-add-menu')">취소</button>
        <button class="btn btn-primary" onclick="submitAddMenu()">추가</button>
      </div>
    </div>
  </div>
</div>


<!-- 관리자 승인 모달 -->
<div class="modal-overlay" id="modal-admin">
  <div class="modal" style="width:520px;">
    <div class="modal-header">
      <h2>관리자 · 가입 승인</h2>
      <button class="modal-close" onclick="closeModal('modal-admin')">×</button>
    </div>
    <div class="modal-body">
      <div style="color:var(--text-muted);font-size:12px;margin-bottom:10px;">
        전체 사용자 목록을 표시합니다. (승인대기/승인/반려)
      </div>
      <div id="admin-users"></div>
    </div>
  </div>
</div>

<!-- 이미지 편집기 모달 (크게) -->
<div class="modal-overlay" id="modal-editor">
  <div class="modal" style="width:1100px;max-width:98vw;">
    <div class="modal-header">
      <h2>이미지 편집</h2>
      <button class="modal-close" onclick="closeImageEditor()">×</button>
    </div>
    <div class="modal-body">
      <div style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:10px;">
        <select id="ed-tool" style="width:auto;min-width:150px;">
          <option value="select">🖱️ 선택/이동</option>
          <option value="pen">✍️ 펜</option>
          <option value="rect">▭ 사각형</option>
          <option value="arrow">➡️ 화살표</option>
          <option value="check">✅ 체크</option>
          <option value="text">🔤 텍스트</option>
        </select>

        <select id="ed-color" style="width:auto;min-width:120px;">
          <option value="#ff0000">🔴 빨강</option>
          <option value="#007bff">🔵 파랑</option>
          <option value="#ffc107">🟡 노랑</option>
          <option value="#00c853">🟢 초록</option>
          <option value="#000000">⚫ 검정</option>
          <option value="#ffffff">⚪ 흰색</option>
        </select>

        <select id="ed-size" style="width:auto;min-width:110px;">
          <option value="2">얇게</option>
          <option value="4" selected>보통</option>
          <option value="7">굵게</option>
          <option value="10">아주굵게</option>
        </select>

        <label class="btn btn-secondary" style="padding:6px 12px;cursor:pointer;">
          📎 이미지 불러오기
          <input type="file" id="ed-file" accept="image/*" style="display:none;">
        </label>

        <button class="btn btn-secondary" type="button" onclick="editorClearAll()">🧹 전체 초기화</button>
        <button class="btn btn-secondary" type="button" onclick="editorUndo()">↩️ Undo (Ctrl+Z)</button>
        <span style="margin-left:auto;color:var(--text-muted);font-size:12px;">도형/텍스트는 클릭 후 드래그로 이동</span>
      </div>

      <div class="upload-area" id="ed-paste-hint" style="cursor:default;margin-bottom:10px;">
        <div class="upload-icon">🖼️</div>
        <div>여기에 캡쳐를 <b>Ctrl+V</b>로 붙여넣거나, 위에서 이미지 불러오기</div>
      </div>

      <div style="border:1px solid var(--border);border-radius:10px;overflow:hidden;background:#fff;">
        <canvas id="ed-canvas" width="1400" height="820" style="width:100%;height:auto;display:block;"></canvas>
      </div>

      <div class="form-actions" style="margin-top:14px;">
        <button class="btn btn-secondary" onclick="closeImageEditor()">취소</button>
        <button class="btn btn-primary" onclick="saveImageEditor()">저장</button>
      </div>
    </div>
  </div>
</div>


<!-- 기준정보 관리 모달 -->
<div class="modal-overlay" id="modal-master">
  <div class="modal" style="width:820px;max-width:98vw;">
    <div class="modal-header">
      <h2>기준정보 관리</h2>
      <button class="modal-close" onclick="closeModal('modal-master')">×</button>
    </div>
    <div class="modal-body">
      <div style="display:flex;gap:8px;margin-bottom:12px;flex-wrap:wrap;align-items:center;">
        <button class="btn btn-secondary" id="md-tab-menus" onclick="switchMasterTab('menus')">메뉴</button>
        <span style="margin-left:auto;color:var(--text-muted);font-size:12px;">※ 기준정보는 누구나 수정 가능합니다.</span>
      </div>
      <div id="md-view-menus"></div>
    </div>
  </div>
</div>

<!-- 계정 관리 모달 (비밀번호 변경) -->
<div class="modal-overlay" id="modal-account">
  <div class="modal" style="width:420px;">
    <div class="modal-header">
      <h2>계정 관리</h2>
      <button class="modal-close" onclick="closeModal('modal-account')">×</button>
    </div>
    <div class="modal-body">
      <div style="color:var(--text-muted);font-size:12px;margin-bottom:10px;">비밀번호 변경</div>
      <div class="form-row">
        <label>기존 비밀번호</label>
        <input type="password" id="pw-old" placeholder="기존 비밀번호">
      </div>
      <div class="form-row">
        <label>새 비밀번호</label>
        <input type="password" id="pw-new" placeholder="6자 이상">
      </div>
      <div class="form-row">
        <label>새 비밀번호 확인</label>
        <input type="password" id="pw-new2" placeholder="새 비밀번호 확인">
      </div>
      <div class="form-actions">
        <button class="btn btn-secondary" onclick="closeModal('modal-account')">취소</button>
        <button class="btn btn-primary" onclick="changePassword()">변경</button>
      </div>
      <div id="pw-msg" style="margin-top:10px;color:var(--priority-mid);font-size:12px;"></div>
    </div>
  </div>
</div>

<!-- ──────────────────── JS ──────────────────── -->
<script>
// ─── STATE ───
let state = {
  systems: [],
  menus: {},
  selectedSystem: null,
  selectedMenu: null,
  currentTab: 'dash',
  listMenuFilter: '',
  sortBy: 'created_at',
  sortDir: 'desc',
  searchQuery: '',
  dateStart: '',
  dateEnd: '',
  filterCreator: '',
  filterActionBy: ''
};


let currentUser = null;

function escapeHtml(str){
  if(str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;')
    .replace(/'/g,'&#39;');
}

function roleDisplayName(role){
  const r = (role||'').toLowerCase();
  if(r==='admin' || r==='administrator') return '관리자';
  if(r==='dev') return '개발사';
  return '사용자'; // ax 기본
}
function applyRoleUI(){
  const label = roleDisplayName(currentUser?.role);
  const titleEl = document.getElementById('app-title');
  if(titleEl) titleEl.textContent = `⚙ DX시스템 개선 이력 관리 (${label})`;
  const userEl = document.getElementById('user-label');
  if(userEl) userEl.textContent = `${currentUser?.username||''} / ${currentUser?.full_name||''} (${label})`;
  const adminBtn = document.getElementById('btn-admin');
  if(adminBtn) adminBtn.style.display = (String(currentUser?.role||'').toLowerCase()==='admin') ? 'inline-flex' : 'none';
}

let authMode = 'login'; // 'login' | 'signup'
window.addEventListener('error', (e)=>{
  try{ setAuthMessage('화면 오류: ' + (e?.message||'unknown')); }catch(_){}
});
window.addEventListener('unhandledrejection', (e)=>{
  try{ setAuthMessage('요청 실패: ' + (e?.reason?.message||e?.reason||'unknown')); }catch(_){}
});


function setAuthMessage(msg, isError=true){
  const el = document.getElementById('auth-msg');
  if(!el) return;
  el.style.color = isError ? 'var(--priority-high)' : 'var(--status-done)';
  el.textContent = msg || '';
}

function switchAuthMode(){
  authMode = (authMode === 'login') ? 'signup' : 'login';
  const exName = document.getElementById('auth-extra-name');
  const exEmail = document.getElementById('auth-extra-email');
  if(exName) exName.style.display = (authMode==='signup') ? 'block' : 'none';
  if(exEmail) exEmail.style.display = (authMode==='signup') ? 'block' : 'none';
  document.getElementById('auth-title').textContent = authMode === 'login' ? '로그인' : '가입 신청';
  document.querySelector('#auth-overlay .btn.btn-primary').textContent = authMode === 'login' ? '로그인' : '가입 신청';
  document.querySelector('#auth-overlay .btn.btn-secondary').textContent = authMode === 'login' ? '회원가입' : '로그인';
  setAuthMessage('');
}

async function submitAuth(){
  setAuthMessage('로그인 요청 중...', false);
  try{
    const username = document.getElementById('auth-username').value.trim();
    const password = document.getElementById('auth-password').value;
    if(!username || !password){ setAuthMessage('아이디/비밀번호를 입력해주세요'); return; }

    if(authMode === 'signup'){
      const full_name = (document.getElementById('auth-fullname')?.value || '').trim();
      const email = (document.getElementById('auth-email')?.value || '').trim();
      if(!full_name){ setAuthMessage('이름을 입력해주세요'); return; }
      if(!email){ setAuthMessage('이메일을 입력해주세요'); return; }

      const res = await POST('/api/auth/signup', {username, password, full_name, email});
      if(res.error){ setAuthMessage(res.error); return; }
      setAuthMessage(res.message || '가입 신청 완료', false);

      // 가입 후 로그인 모드로 전환
      authMode = 'login';
      const exName = document.getElementById('auth-extra-name');
      const exEmail = document.getElementById('auth-extra-email');
      if(exName) exName.style.display = 'none';
      if(exEmail) exEmail.style.display = 'none';
      document.getElementById('auth-title').textContent = '로그인';
      document.querySelector('#auth-overlay .btn.btn-primary').textContent = '로그인';
      document.querySelector('#auth-overlay .btn.btn-secondary').textContent = '회원가입';
      if(document.getElementById('auth-fullname')) document.getElementById('auth-fullname').value='';
      if(document.getElementById('auth-email')) document.getElementById('auth-email').value='';
      return;
    }

    const res = await POST('/api/auth/login', {username, password});
    if(res.error){ setAuthMessage(res.error); return; }
    await afterLogin();
  }catch(err){
    setAuthMessage('오류: ' + (err?.message || err));
    console.error(err);
  }
}

async function afterLogin(){
  const me = await GET('/api/auth/me');
  if(me.user){
    currentUser = me.user;
    const ao=document.getElementById('auth-overlay'); if(ao){ao.parentNode.removeChild(ao);} 
    document.getElementById('app-layout').style.display = 'flex';
    applyRoleUI();
    // 권한 라벨
    const roleTxt = (currentUser.role==='admin') ? ' (ADMIN)' : (currentUser.role==='dev' ? ' (DEV)' : ' (AX)');
    document.getElementById('user-label').textContent += roleTxt;
    document.getElementById('btn-admin').style.display = (currentUser.role==='admin') ? 'inline-flex' : 'none';
    await init();
  } else {
    setAuthMessage('로그인 정보 확인 실패');
  }
}

async function logout(){
  await POST('/api/auth/logout', {});
  location.reload();
}


async function openAdmin(){
  document.getElementById('modal-admin').classList.add('show');
  const list = await GET('/api/admin/users');
  const box = document.getElementById('admin-users');

  if(!list || list.length===0){
    box.innerHTML = '<div class="empty-state" style="padding:30px 10px;"><div class="empty-icon">👤</div><p>등록된 사용자가 없습니다.</p></div>';
    return;
  }

  const badge = (st)=>{
    if(st==='approved') return '<span class="badge badge-done">승인</span>';
    if(st==='pending') return '<span class="badge badge-progress">승인대기</span>';
    return '<span class="badge badge-hold">반려</span>';
  };

  const roleBadge = (r)=>{
    if(r==='admin') return 'ADMIN';
    if(r==='dev') return '개발사';
    return '사용자';
  };

  let html = '<table class="record-table"><thead><tr>' +
             '<th>아이디</th><th>권한</th><th>조치 상태</th><th>가입일</th><th style="width:260px;">처리</th>' +
             '</tr></thead><tbody>';

  list.forEach(u=>{
    const role = (u.role==='user') ? 'ax' : u.role;
    let roleSel = '';
    if(currentUser && currentUser.role==='admin' && u.role!=='admin'){
      roleSel = `<select style="width:auto;min-width:160px;" onchange="setUserRole(${u.id}, this.value)">
        <option value="ax" ${role==='ax'?'selected':''}>사용자</option>
        <option value="dev" ${role==='dev'?'selected':''}>개발사</option>
      </select>`;
    } else {
      roleSel = `<span style="color:var(--text-muted);font-size:12px;">${roleBadge(role)}</span>`;
    }

    let actions = '';
    if(u.role!=='admin' && u.status==='pending'){
      actions = `<button class="btn btn-primary" style="padding:6px 10px;" onclick="approveUser(${u.id})">승인</button>
                 <button class="btn btn-danger" style="padding:6px 10px;" onclick="rejectUser(${u.id})">반려</button>`;
    } else {
      actions = '<span style="color:var(--text-muted);font-size:12px;">-</span>';
    }

    html += `<tr>
      <td style="font-weight:600;">${u.username}</td>
      <td>${roleSel}</td>
      <td>${badge(u.status)}</td>
      <td style="color:var(--text-muted);white-space:nowrap;">${(u.created_at||'').substring(0,10)}</td>
      <td style="display:flex;gap:6px;justify-content:flex-end;flex-wrap:wrap;align-items:center;">${actions}</td>
    </tr>`;
  });

  html += '</tbody></table>';
  box.innerHTML = html;
}

async function approveUser(userId){
  await POST('/api/admin/approve_user', {user_id:userId});
  await openAdmin();
}
async function rejectUser(userId){
  await POST('/api/admin/reject_user', {user_id:userId});
  await openAdmin();
}
async function setUserRole(userId, role){
  const res = await POST('/api/admin/set_role', {user_id:userId, role:role});
  if(res.error){ alert(res.error); return; }
  openAdmin();
}


// ─── API ───
async function GET(url){
  try{
    const r = await fetch(url, { cache:'no-store', credentials:'same-origin' });
    const t = await r.text();
    try { return JSON.parse(t || '{}'); }
    catch(e){ return { error: '응답(JSON) 파싱 실패', raw: t }; }
  }catch(err){
    return { error: '서버 접속 실패: ' + (err?.message || err) };
  }
}

async function POST(url, body){
  try{
    const r = await fetch(url, {
      method:'POST',
      headers:{ 'Content-Type':'application/json' },
      body: JSON.stringify(body||{}),
      credentials:'same-origin'
    });
    const t = await r.text();
    try { return JSON.parse(t || '{}'); }
    catch(e){ return { error: '응답(JSON) 파싱 실패', raw: t }; }
  }catch(err){
    return { error: '서버 접속 실패: ' + (err?.message || err) };
  }
}


// ─── UTIL ───
function getSysIcon(name){
  const n = (name||'').toUpperCase();
  if(n.includes('MLD')) return '🧰';
  if(n.includes('LAB')) return '🧪';
  if(n.includes('QCX') || n.includes('QC')) return '✅';
  if(n.includes('PLM')) return '🧩';
  if(n.includes('EAM')) return '🏭';
  return '🛠️';
}

function applyUrlParams(){
  const p = new URLSearchParams(location.search);
  if(p.get('tab')) state.currentTab = p.get('tab');
  if(p.get('sys')) state.selectedSystem = parseInt(p.get('sys'));
  if(p.get('menu')) state.listMenuFilter = p.get('menu') || '';
  if(p.get('sort')) state.sortBy = p.get('sort');
  if(p.get('dir')) state.sortDir = p.get('dir');
}

function syncUrlParams(){
  const p = new URLSearchParams(location.search);
  if(state.currentTab) p.set('tab', state.currentTab);
  if(state.selectedSystem) p.set('sys', state.selectedSystem);
  if(state.listMenuFilter!==undefined) p.set('menu', state.listMenuFilter || '');
  if(state.sortBy) p.set('sort', state.sortBy);
  if(state.sortDir) p.set('dir', state.sortDir);
  history.replaceState(null,'', location.pathname + '?' + p.toString());
}

// sorting helpers
function sortLabel(key,label){
  const mark = (state.sortBy===key) ? (state.sortDir==='asc' ? ' ▲' : ' ▼') : '';
  return label + mark;
}
function toggleSort(key){
  if(state.sortBy===key){
    state.sortDir = (state.sortDir==='asc') ? 'desc' : 'asc';
  }else{
    state.sortBy = key;
    state.sortDir = (key==='created_at' || key==='updated_at') ? 'desc' : 'asc';
  }
  syncUrlParams();
  renderList(document.getElementById('filter-status')?.value, document.getElementById('filter-type')?.value, document.getElementById('filter-menu')?.value);
}

// account
function openAccount(){
  document.getElementById('pw-old').value='';
  document.getElementById('pw-new').value='';
  document.getElementById('pw-new2').value='';
  document.getElementById('pw-msg').textContent='';
  document.getElementById('modal-account').classList.add('show');
}
async function changePassword(){
  const oldPw = document.getElementById('pw-old').value;
  const newPw = document.getElementById('pw-new').value;
  const newPw2 = document.getElementById('pw-new2').value;
  const msg = document.getElementById('pw-msg');
  if(!oldPw || !newPw || !newPw2){ msg.textContent='모든 값을 입력해주세요'; return; }
  if(newPw.length < 6){ msg.textContent='새 비밀번호는 6자 이상이어야 합니다'; return; }
  if(newPw !== newPw2){ msg.textContent='새 비밀번호 확인이 일치하지 않습니다'; return; }
  const res = await POST('/api/auth/change_password', {old_password: oldPw, new_password: newPw});
  if(res.error){ msg.style.color='var(--priority-high)'; msg.textContent=res.error; return; }
  msg.style.color='var(--status-done)'; msg.textContent='변경되었습니다.';
  setTimeout(()=>{ closeModal('modal-account'); }, 600);
}

// master data
let masterTab = 'menus';
function openMasterData(){
  // 유형 탭 제거 (메뉴만 관리)
  masterTab = 'menus';
  document.getElementById('modal-master').classList.add('show');
  renderMasterMenus();
}

function switchMasterTab(t){
  // 호환을 위해 남겨두지만, 항상 메뉴 탭만 사용
  masterTab = 'menus';
  document.getElementById('md-view-menus').style.display = 'block';
  const tabMenus = document.getElementById('md-tab-menus');
  if(tabMenus){ tabMenus.classList.add('btn-primary'); tabMenus.classList.remove('btn-secondary'); }
}

function renderMasterData(){
  // 메뉴만 렌더
  renderMasterMenus();
}

async function renderMasterMenus(){
  // 시스템별 메뉴 관리
  if(!window.masterMenuSystemId){
    window.masterMenuSystemId = state.selectedSystem || (state.systems && state.systems[0] ? state.systems[0].id : null);
  }
  const sysId = window.masterMenuSystemId;
  const systems = state.systems || await GET('/api/systems') || [];
  const menus = sysId ? (await GET('/api/menus?system_id=' + sysId) || []) : [];

  let html = `
    <div style="display:flex;gap:8px;align-items:center;margin-bottom:10px;flex-wrap:wrap;">
      <div style="font-weight:800;">메뉴 (${menus.length})</div>
      <div style="margin-left:auto;display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
        <select id="md-menu-system" style="width:auto;min-width:180px;" onchange="window.masterMenuSystemId=this.value; renderMasterMenus();">
          ${systems.map(s=>`<option value="${s.id}" ${String(s.id)===String(sysId)?'selected':''}>${escapeHtml(s.name)}</option>`).join('')}
        </select>
        <input id="md-menu-name" placeholder="새 메뉴명" style="width:220px;">
        <button class="btn btn-primary" style="padding:6px 10px;" onclick="mdAddMenu()">추가</button>
      </div>
    </div>
  `;
  if(!sysId){
    html += '<div class="empty-state" style="padding:20px 10px;"><div class="empty-icon">🗂️</div><p>시스템을 먼저 선택해주세요.</p></div>';
  }else if(menus.length===0){
    html += '<div class="empty-state" style="padding:20px 10px;"><div class="empty-icon">🗂️</div><p>등록된 메뉴가 없습니다.</p></div>';
  }else{
    html += '<table class="record-table"><thead><tr><th>메뉴명</th><th style="width:140px;text-align:right;">관리</th></tr></thead><tbody>';
    menus.forEach(m=>{
      html += `<tr><td style="font-weight:700;">${escapeHtml(m.name)}</td><td style="text-align:right;">
        <button class="btn btn-danger" style="padding:6px 10px;" onclick="mdDeleteMenu(${m.id})">삭제</button>
      </td></tr>`;
    });
    html += '</tbody></table>';
  }
  document.getElementById('md-view-menus').innerHTML = html;
}
async function mdAddMenu(){
  const name = (document.getElementById('md-menu-name').value||'').trim();
  const sysId = window.masterMenuSystemId || state.selectedSystem;
  if(!sysId){ alert('시스템을 먼저 선택해주세요'); return; }
  if(!name) return;
  const res = await POST('/api/menus/add', { system_id: sysId, name });
  if(res.error){ alert(res.error); return; }

  // 캐시/화면 갱신
  state.menus[sysId] = await GET('/api/menus?system_id=' + sysId);
  renderSidebar();
  refreshView();
  renderMasterMenus();
  document.getElementById('md-menu-name').value='';
}
async function mdDeleteMenu(menuId){
  if(!confirm('이 메뉴와 관련 이력을 삭제할까요?')) return;
  const res = await POST('/api/menus/delete', { id: menuId, system_id: state.selectedSystem });
  if(res.error){ alert(res.error); return; }
  state.menus[state.selectedSystem] = res;
  renderSidebar();
  refreshView();
  renderMasterMenus();
}
async function renderMasterTypes(){
  const types = await GET('/api/types') || [];
  let html = `
    <div style="display:flex;gap:8px;align-items:center;margin-bottom:10px;flex-wrap:wrap;">
      <div style="font-weight:800;">유형 (${types.length})</div>
      <div style="margin-left:auto;display:flex;gap:8px;">
        <input id="md-type-name" placeholder="새 유형명" style="width:220px;">
        <button class="btn btn-primary" style="padding:6px 10px;" onclick="mdAddType()">추가</button>
      </div>
    </div>
  `;
  if(types.length===0){
    html += '<div class="empty-state" style="padding:20px 10px;"><div class="empty-icon">🏷️</div><p>등록된 유형이 없습니다.</p></div>';
  }else{
    html += '<table class="record-table"><thead><tr><th>유형명</th><th style="width:140px;text-align:right;">관리</th></tr></thead><tbody>';
    types.forEach(t=>{
      html += `<tr><td style="font-weight:700;">${t.name}</td><td style="text-align:right;">
        <button class="btn btn-danger" style="padding:6px 10px;" onclick="mdDeleteType(${t.id})">삭제</button>
      </td></tr>`;
    });
    html += '</tbody></table>';
  }
  document.getElementById('md-view-types').innerHTML = html;
}
async function mdAddType(){
  const name = (document.getElementById('md-type-name').value||'').trim();
  if(!name) return;
  const res = await POST('/api/types/add', { name });
  if(res.error){ alert(res.error); return; }
  renderMasterTypes();
  // refresh register types if modal open
  try{ await loadTypesIntoRegister(); }catch(e){}
  document.getElementById('md-type-name').value='';
}
async function mdDeleteType(id){
  if(!confirm('해당 유형을 삭제할까요?')) return;
  const res = await POST('/api/types/delete', { id });
  if(res.error){ alert(res.error); return; }
  renderMasterTypes();
  try{ await loadTypesIntoRegister(); }catch(e){}
}

function openImageViewer(src){
  const m = document.getElementById('modal-imgview');
  const img = document.getElementById('imgview-img');
  img.src = src || '';
  m.classList.add('show');
}
function closeImageViewer(){
  const m = document.getElementById('modal-imgview');
  const img = document.getElementById('imgview-img');
  img.src = '';
  m.classList.remove('show');
}

function onRegFileChange(file){
  if(!file) return;
  // 파일 크기 제한: 10MB
  const maxSize = 10 * 1024 * 1024; // 10MB in bytes
  if(file.size > maxSize){
    alert(`파일 크기가 너무 큽니다. 최대 10MB까지 업로드 가능합니다.\n현재 파일 크기: ${(file.size / 1024 / 1024).toFixed(2)}MB`);
    const rf = document.getElementById('reg-file');
    if(rf) rf.value = '';
    return;
  }
  const reader = new FileReader();
  reader.onload = () => {
    document.getElementById('reg-file-name').value = file.name || '';
    document.getElementById('reg-file-data').value = reader.result || '';
    document.getElementById('reg-file-preview-name').textContent = file.name || '';
    document.getElementById('reg-file-preview').style.display = 'block';
  };
  reader.readAsDataURL(file);
}
function downloadRegFile(){
  const name = document.getElementById('reg-file-name').value || 'attachment';
  const data = document.getElementById('reg-file-data').value || '';
  if(!data){ alert('첨부된 파일이 없습니다.'); return; }
  const a = document.createElement('a');
  a.href = data;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
}

// ─── INIT ───
async function init() {
  applyUrlParams();
  state.systems = await GET('/api/systems');
  if (state.systems.length > 0) {
    // URL에 sys가 있으면 우선 적용
    if (!state.selectedSystem) state.selectedSystem = state.systems[0].id;
    if (!state.systems.find(s=>s.id===state.selectedSystem)) state.selectedSystem = state.systems[0].id;
    state.menus[state.selectedSystem] = await GET('/api/menus?system_id=' + state.selectedSystem);
    state.listMenuFilter = '';
  }
  document.getElementById('reg-date').value = (new Date()).toISOString().slice(0,16);

  // 저장된 테마 복원
  if (localStorage.getItem('theme') === 'light') {
    document.body.classList.add('light-theme');
    document.getElementById('theme-label').textContent = '☀️ 라이트';
  }

  await loadTypesIntoRegister();
  editorSetupOnce();
  renderSidebar();
  renderDashboard();

  // 알림 최초 로드 및 30초마다 자동 갱신
  loadNotifications();
  setInterval(loadNotifications, 30000);
}

// ─── SIDEBAR ───
function renderSidebar() {
  const el = document.getElementById('sidebar-systems');
  let html = '';
  state.systems.forEach(sys => {
    const isActive = state.selectedSystem === sys.id;
    html += `<div class="sidebar-section">
      <div class="system-tab ${isActive ? 'active' : ''}" onclick="selectSystem(${sys.id})">
        <div class="sys-icon">${getSysIcon(sys.name)}</div>
        <div class="sys-name">${sys.name}</div>
        ${(currentUser && currentUser.role==='admin') ? `<button class="sys-delete" onclick="event.stopPropagation(); deleteSystem(${sys.id})">×</button>` : ``}
      </div>
    </div>`;
  });
  el.innerHTML = html;
}


// ─── TAB 전환 ───
function switchTab(tab) {
  state.currentTab = tab;
  document.getElementById('tab-dash').className = 'ctab' + (tab === 'dash' ? ' active' : '');
  document.getElementById('tab-list').className = 'ctab' + (tab === 'list' ? ' active' : '');
  document.getElementById('view-dash').style.display = tab === 'dash' ? 'block' : 'none';
  document.getElementById('view-list').style.display = tab === 'list' ? 'block' : 'none';
  if (tab === 'dash') renderDashboard(); else renderList();
  updateBreadcrumb();
  syncUrlParams();
}

function updateBreadcrumb() {
  const sys = state.systems.find(s => s.id === state.selectedSystem);
  let bc = '';
  if (sys) bc += `<span>${sys.name}</span><span class="sep">›</span>`;
  bc += `<span class="cur">${state.currentTab === 'dash' ? '대시보드' : '목록'}</span>`;
  document.getElementById('breadcrumb').innerHTML = bc;
}


// ─── 시스템/메뉴 선택 ───
async function selectSystem(sysId) {
  state.selectedSystem = sysId;
  // 사이드바에 메뉴를 노출하지 않으므로, 목록 필터용 메뉴만 초기화
  state.listMenuFilter = '';
  if (!state.menus[sysId]) state.menus[sysId] = await GET('/api/menus');
  renderSidebar();
  refreshView();
}

function selectSystemFromDash(sysId){
  // 대시보드 카드 클릭 → 해당 시스템으로 목록 이동
  try{
    selectSystem(sysId);
    switchTab('list');
  }catch(e){}
}


function selectMenu(menuId) {
  // (사이드바 메뉴 리스트 제거) 목록 필터에서만 사용
  state.listMenuFilter = menuId || '';
  refreshView();
}

function performSearch() {
  const searchInput = document.getElementById('search-input');
  if (searchInput) {
    state.searchQuery = searchInput.value.trim();
    renderList();
  }
}

function applyFilters() {
  // 모든 필터 값을 state에 저장
  const dateStartEl = document.getElementById('filter-date-start');
  const dateEndEl = document.getElementById('filter-date-end');
  const creatorEl = document.getElementById('filter-creator');
  const actionByEl = document.getElementById('filter-action-by');

  if (dateStartEl) state.dateStart = dateStartEl.value;
  if (dateEndEl) state.dateEnd = dateEndEl.value;
  if (creatorEl) state.filterCreator = creatorEl.value.trim();
  if (actionByEl) state.filterActionBy = actionByEl.value.trim();

  // renderList 호출
  const statusFilter = document.getElementById('filter-status')?.value || '';
  const typeFilter = document.getElementById('filter-type')?.value || '';
  const menuFilter = document.getElementById('filter-menu')?.value || '';

  renderList(statusFilter, typeFilter, menuFilter);
}

function refreshView() {
  if (state.currentTab === 'dash') renderDashboard(); else renderList();
  updateBreadcrumb();
  syncUrlParams();
}

// ─── DASHBOARD ───

function openSystemFromDash(systemId){
  selectSystem(systemId).then(()=>{
    switchTab('list');
    syncUrlParams();
  });
}

async function renderDashboard() {
  const data = await GET('/api/dashboard');
  const el = document.getElementById('view-dash');
  if(!el){ return; }

  // 전체 요약
  let totalAll = 0, recvAll = 0, reviewAll = 0, doneAll = 0, verifyAll = 0;
  (data||[]).forEach(s=>{
    totalAll += (s.total||0);
    recvAll += (s.recv||0);
    reviewAll += (s.review||0);
    doneAll += (s.done||0);
    verifyAll += (s.verify||0);
  });

  // 상단 5개 카드 (한 줄)
  const summaryHtml = `
    <div class="dash-summary" style="grid-template-columns:repeat(5,1fr);">
      <div class="dash-summary-card"><div class="ds-num">${totalAll}</div><div class="ds-label">전체 항목</div></div>
      <div class="dash-summary-card"><div class="ds-num">${recvAll}</div><div class="ds-label">접수</div></div>
      <div class="dash-summary-card"><div class="ds-num">${reviewAll}</div><div class="ds-label">검토중(개발사)</div></div>
      <div class="dash-summary-card"><div class="ds-num">${doneAll}</div><div class="ds-label">완료(개발사)</div></div>
      <div class="dash-summary-card"><div class="ds-num">${verifyAll}</div><div class="ds-label">검증완료(AX)</div></div>
    </div>
  `;

  // 시스템별 카드: 개선률(완료+검증완료) / 전체
  const cards = (data||[]).map(s=>{
    const total = s.total||0;
    const closed = (s.done||0) + (s.verify||0);
    const rate = total>0 ? Math.round((closed/total)*1000)/10 : 0; // 0.1단위
    const bar = Math.min(100, Math.max(0, rate));
    return `
      <div class="dash-card" style="cursor:pointer;" onclick="selectSystemFromDash(${s.system_id})">
        <div class="dash-card-header">
          <h3>${escapeHtml(s.system_name||'')}</h3>
          <div class="dash-rate">${rate}<span>%</span></div>
        </div>
        <div style="display:flex;gap:10px;align-items:center;margin-bottom:10px;flex-wrap:wrap;color:var(--text-muted);font-size:12px;">
          <span>전체 <b style="color:var(--text-primary);">${total}</b></span>
          <span>접수 <b style="color:var(--text-primary);">${s.recv||0}</b></span>
          <span>검토 <b style="color:var(--text-primary);">${s.review||0}</b></span>
          <span>완료 <b style="color:var(--text-primary);">${s.done||0}</b></span>
          <span>검증 <b style="color:var(--text-primary);">${s.verify||0}</b></span>
        </div>
        <div class="prog-bar-wrap"><div class="prog-bar" style="width:${bar}%;"></div></div>
        <div style="display:flex;justify-content:space-between;color:var(--text-muted);font-size:11px;">
          <span>개선완료 ${closed} / ${total}</span>
          <span>${rate}%</span>
        </div>
      </div>
    `;
  }).join('');

  el.innerHTML = summaryHtml + `<div class="dash-grid">${cards || '<div class="empty-state"><div class="empty-icon">📭</div><p>데이터가 없습니다</p></div>'}</div>`;
}


function goToSystemList(sysId){
  // 대시보드 카드 클릭 → 해당 시스템 목록으로 이동
  state.selectedSystem = sysId;
  state.currentTab = 'list';
  document.getElementById('tab-dash').className = 'ctab';
  document.getElementById('tab-list').className = 'ctab active';
  document.getElementById('view-dash').style.display = 'none';
  document.getElementById('view-list').style.display = 'block';
  renderSidebar();
  renderList();
  updateBreadcrumb();
}


// ─── LIST ───
async function renderList(statusFilter, typeFilter, menuFilter) {
  // 시스템 선택이 없으면 메뉴필터는 의미가 없으므로 초기화
  if(!state.selectedSystem){ state.listMenuFilter = ''; }
  // menuFilter: '' | menu_id
  if (menuFilter === undefined || menuFilter === null) menuFilter = state.listMenuFilter || '';
  else state.listMenuFilter = menuFilter;

  // 메뉴 목록 로드(필터용)
  if (state.selectedSystem && !state.menus[state.selectedSystem]) {
    state.menus[state.selectedSystem] = await GET('/api/menus?system_id=' + state.selectedSystem);
  }
  const menus = state.menus[state.selectedSystem] || [];

  let url = '/api/records?';
  if (state.selectedSystem) url += 'system_id=' + state.selectedSystem + '&';
  if (menuFilter) url += 'menu_id=' + menuFilter + '&';
  if (statusFilter) url += 'status=' + encodeURIComponent(statusFilter) + '&';
  if (typeFilter) url += 'type=' + encodeURIComponent(typeFilter) + '&';

  let records = await GET(url);

  // 검색 필터링 (클라이언트)
  if (state.searchQuery && Array.isArray(records)) {
    const query = state.searchQuery.toLowerCase();
    records = records.filter(r => {
      const title = String(r.title || '').toLowerCase();
      const description = String(r.description || '').toLowerCase();
      const issueNumber = String(r.issue_number || '').toLowerCase();
      return title.includes(query) || description.includes(query) || issueNumber.includes(query);
    });
  }

  // 날짜 범위 필터링 (클라이언트)
  if (Array.isArray(records)) {
    if (state.dateStart) {
      records = records.filter(r => {
        const createdDate = (r.created_at || '').substring(0, 10); // YYYY-MM-DD
        return createdDate >= state.dateStart;
      });
    }
    if (state.dateEnd) {
      records = records.filter(r => {
        const createdDate = (r.created_at || '').substring(0, 10);
        return createdDate <= state.dateEnd;
      });
    }
  }

  // 등록자 필터링 (클라이언트)
  if (state.filterCreator && Array.isArray(records)) {
    const creatorQuery = state.filterCreator.toLowerCase();
    records = records.filter(r => {
      const creator = String(r.created_by || '').toLowerCase();
      return creator.includes(creatorQuery);
    });
  }

  // 조치자 필터링 (클라이언트)
  if (state.filterActionBy && Array.isArray(records)) {
    const actionByQuery = state.filterActionBy.toLowerCase();
    records = records.filter(r => {
      const actionBy = String(r.action_by || '').toLowerCase();
      return actionBy.includes(actionByQuery);
    });
  }

  // 정렬(클라이언트)
  if(Array.isArray(records) && state.sortBy){
    const k = state.sortBy;
    const dir = (state.sortDir==='asc') ? 1 : -1;
    records = records.slice().sort((a,b)=>{
      let av=a[k], bv=b[k];
      if(k==='created_at' || k==='updated_at'){
        return String(av||'').localeCompare(String(bv||'')) * dir;
      }
      if(k==='priority'){
        const map={'높음':3,'중':2,'낮음':1};
        return ((map[av]||0)-(map[bv]||0))*dir;
      }
      return String(av||'').localeCompare(String(bv||''),'ko') * dir;
    });
  }

  const el = document.getElementById('view-list');

  let menuOptions = `<option value="">메뉴 전체</option>`;
  menus.forEach(m => {
    menuOptions += `<option value="${m.id}" ${String(menuFilter) === String(m.id) ? 'selected' : ''}>${m.name}</option>`;
  });

  let html = `<div class="filter-bar" style="flex-wrap:wrap;gap:8px;">
    <select id="filter-menu" onchange="applyFilters()">
      ${menuOptions}
    </select>
    <select id="filter-status" onchange="applyFilters()">
      <option value="">조치 상태 전체</option>
      <option value="접수" ${statusFilter === '접수' ? 'selected' : ''}>접수</option>
      <option value="검토중(개발사)" ${statusFilter === '검토중(개발사)' ? 'selected' : ''}>검토중(개발사)</option>
      <option value="완료(개발사)" ${statusFilter === '완료(개발사)' ? 'selected' : ''}>완료(개발사)</option>
      <option value="검증완료(AX)" ${statusFilter === '검증완료(AX)' ? 'selected' : ''}>검증완료(AX)</option>
    </select>
    <select id="filter-type" onchange="applyFilters()">
      <option value="">유형 전체</option>
      <option value="오류" ${typeFilter === '오류' ? 'selected' : ''}>오류</option>
      <option value="기능 추가" ${typeFilter === '기능 추가' ? 'selected' : ''}>기능 추가</option>
      <option value="기타" ${typeFilter === '기타' ? 'selected' : ''}>기타</option>
    </select>

    <input type="date" id="filter-date-start" placeholder="시작일" value="${state.dateStart || ''}" style="background:var(--bg-input);border:1px solid var(--border);color:var(--text-primary);padding:6px 10px;border-radius:6px;font-size:12px;" onchange="applyFilters()">
    <input type="date" id="filter-date-end" placeholder="종료일" value="${state.dateEnd || ''}" style="background:var(--bg-input);border:1px solid var(--border);color:var(--text-primary);padding:6px 10px;border-radius:6px;font-size:12px;" onchange="applyFilters()">

    <input type="text" id="filter-creator" placeholder="등록자" value="${state.filterCreator || ''}" style="width:120px;background:var(--bg-input);border:1px solid var(--border);color:var(--text-primary);padding:6px 10px;border-radius:6px;font-size:12px;" onchange="applyFilters()">
    <input type="text" id="filter-action-by" placeholder="조치자" value="${state.filterActionBy || ''}" style="width:120px;background:var(--bg-input);border:1px solid var(--border);color:var(--text-primary);padding:6px 10px;border-radius:6px;font-size:12px;" onchange="applyFilters()">

    <input type="text" id="search-input" placeholder="제목/내용/이슈번호 검색..." value="${state.searchQuery || ''}" style="flex:1;max-width:300px;background:var(--bg-input);border:1px solid var(--border);color:var(--text-primary);padding:6px 10px;border-radius:6px;font-size:12px;outline:none;" onkeypress="if(event.key==='Enter')performSearch()">
    <button class="btn btn-secondary" type="button" style="padding:6px 10px;" onclick="performSearch()">🔍 검색</button>

    <button class="btn btn-secondary" type="button" style="padding:6px 10px;margin-left:auto;" onclick="downloadExcelExport()">⬇ 엑셀 내려받기</button>
    ${ (currentUser && (String(currentUser.role).toLowerCase()==='admin')) ? `
      <button class="btn btn-secondary" type="button" style="padding:6px 10px;" onclick="downloadExcelTemplate()">📄 양식</button>
      <button class="btn btn-secondary" type="button" style="padding:6px 10px;" onclick="triggerExcelImport()">⬆ 업로드</button>
      <input type="file" id="excel-import-file" accept=".xlsx,.csv" style="display:none" onchange="handleExcelImport(this.files[0])">
    ` : `` }
    <span style="color:var(--text-muted);font-size:12px;">총 ${records.length}건</span>

  </div>`;

  if (records.length === 0) {
    html += `<div class="empty-state"><div class="empty-icon">📭</div><p>등록된 항목이 없습니다.<br>＋ 등록 버튼으로 새 항목을 추가해보세요.</p></div>`;
  } else {
    html += `<table class="record-table"><thead><tr>
      <th style="width:44px;">#</th>
      <th class="sortable" onclick="toggleSort('issue_number')">${sortLabel('issue_number','이슈번호')}</th>
      <th class="sortable" onclick="toggleSort('menu_name')">${sortLabel('menu_name','메뉴')}</th>
      <th class="sortable" onclick="toggleSort('type')">${sortLabel('type','유형')}</th>
      <th class="sortable" onclick="toggleSort('title')">${sortLabel('title','제목')}</th>
      <th class="sortable" onclick="toggleSort('priority')">${sortLabel('priority','우선순위')}</th>
      <th class="sortable" onclick="toggleSort('status')">${sortLabel('status','조치 상태')}</th>
      <th class="sortable" onclick="toggleSort('created_at')">${sortLabel('created_at','날짜/요청자')}</th>
      <th class="sortable" onclick="toggleSort('action_by')">${sortLabel('action_by','조치 담당자')}</th>
      <th style="width:28px;"></th>
    </tr></thead><tbody>`;
    records.forEach((r, i) => {
      const statusClass = r.status === '접수' ? 'badge-progress' : r.status === '검토중(개발사)' ? 'badge-type' : r.status === '완료(개발사)' ? 'badge-done' : 'badge-hold';
      const priClass = r.priority === '높음' ? 'pri-high' : r.priority === '중' ? 'pri-mid' : 'pri-low';
      const priIcon = r.priority === '높음' ? '🔴' : r.priority === '중' ? '🟡' : '🔵';
      html += `<tr class="rec-row" onclick="openDetail(${r.id})">
        <td style="color:var(--text-muted);font-size:12px;">${i + 1}</td>
        <td style="color:var(--text-secondary);font-size:12px;font-weight:600;">${r.issue_number || '-'}</td>
        <td style="color:var(--text-secondary);font-size:12px;max-width:120px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${r.menu_name}</td>
        <td><span class="badge badge-type">${r.type}</span></td>
        <td style="font-weight:600;">${r.title}</td>
        <td><span class="${priClass}">${priIcon} ${r.priority}</span></td>
        <td><span class="badge ${statusClass}">${r.status}</span></td>
        <td style="color:var(--text-muted);font-size:12px;white-space:nowrap;">${(r.created_at||'').replace('T',' ').substring(0,16)}${r.created_by ? ' · ' + r.created_by : ''}</td>
        <td style="color:var(--text-muted);font-size:12px;white-space:nowrap;">${r.action_by ? r.action_by : "-"}</td>
        <td style="text-align:center;">${(r.image_data||r.file_data) ? "📎" : ""}${r.action_image_data||r.action_file_data ? " ✅" : ""}</td>
      </tr>`;
    });
    html += `</tbody></table>`;
  }

  el.innerHTML = html;
}


// ─── 등록 모달 ───


// ─────────────────────────────────────────────
// EXCEL: 템플릿/업로드/내려받기
// ─────────────────────────────────────────────
function _currentListQueryParams(){
  const sysId = String((state && state.selectedSystem) || "");
  const menuId = String((document.getElementById("filter-menu")||{}).value || "");
  const status = String((document.getElementById("filter-status")||{}).value || "");
  const type = String((document.getElementById("filter-type")||{}).value || "");
  // 정렬 상태
  const sortBy = String((state && state.sortBy) || "created_at");
  const sortDir = String((state && state.sortDir) || "desc");
  const p = new URLSearchParams();
  if(sysId) p.set("system_id", sysId);
  if(menuId) p.set("menu_id", menuId);
  if(status) p.set("status", status);
  if(type) p.set("type", type);
  if(sortBy) p.set("sort_by", sortBy);
  if(sortDir) p.set("sort_dir", sortDir);
  return p;
}

function downloadExcelTemplate(){
  window.location.href = "/api/excel/template";
}

function downloadExcelExport(){
  const p = _currentListQueryParams();
  window.location.href = "/api/excel/export?" + p.toString();
}

function triggerExcelImport(){
  const el = document.getElementById("excel-import-file");
  if(el) el.click();
}

async function handleExcelImport(file){
  if(!file) return;
  if(!String(file.name||"").toLowerCase().endsWith(".xlsx")){
    alert("xlsx 파일만 업로드 가능합니다.");
    return;
  }
  const reader = new FileReader();
  reader.onload = async () => {
    try{
      const dataUrl = reader.result; // data:...base64,...
      const res = await POST("/api/excel/import", { file_name: file.name, file_data: dataUrl });
      if(res && res.success){
        alert(`업로드 완료: ${res.imported}건 반영 (스킵 ${res.skipped}건)`);
        await renderDashboard();
        await renderList(
          (document.getElementById("filter-status")||{}).value || "",
          (document.getElementById("filter-type")||{}).value || "",
          (document.getElementById("filter-menu")||{}).value || ""
        );
      }else{
        alert(res && res.error ? res.error : "업로드 실패");
      }
    }catch(e){
      alert("업로드 중 오류: " + e);
    }finally{
      const el = document.getElementById("excel-import-file");
      if(el) el.value = "";
    }
  };
  reader.readAsDataURL(file);
}

async function loadTypesIntoRegister(){
  const sel = document.getElementById('reg-type');
  if(!sel) return;
  const types = await GET('/api/types');
  if(!Array.isArray(types) || types.length===0) return;
  const cur = sel.value;
  sel.innerHTML = '';
  types.forEach(t=>{
    const name = t.name || t;
    sel.innerHTML += `<option value="${name}">${name}</option>`;
  });
  if(cur) sel.value = cur;
}

async function openRegister() {
  const selSys = document.getElementById('reg-system');
  selSys.innerHTML = '';
  state.systems.forEach(s => {
    selSys.innerHTML += `<option value="${s.id}" ${s.id === state.selectedSystem ? 'selected' : ''}>${s.name}</option>`;
  });
  await onRegSystemChange();

  if (state.selectedMenu) document.getElementById('reg-menu').value = state.selectedMenu;

  document.getElementById('reg-title').value = '';
  document.getElementById('reg-file-name').value = '';
  document.getElementById('reg-file-data').value = '';
  document.getElementById('reg-file-preview').style.display = 'none';
  document.getElementById('reg-file-preview-name').textContent = '';
  const rf=document.getElementById('reg-file'); if(rf) rf.value='';
  document.getElementById('reg-desc').value = '';
  document.getElementById('reg-repro').value = '';
  document.getElementById('reg-date').value = (new Date()).toISOString().slice(0,16);
  document.getElementById('reg-type').value = '오류';
  document.getElementById('reg-priority').value = '중';
  clearRegImage();
  // 새 등록 시 이전 편집 이력/캔버스가 남지 않도록 초기화
  if (typeof editorClearAll === 'function') {
    try { editorClearAll(); } catch(e) {}
  }

  document.getElementById('modal-register').classList.add('show');
}

async function onRegSystemChange() {
  const sysId = document.getElementById('reg-system').value;
  const menus = sysId ? await GET('/api/menus?system_id=' + sysId) : [];
  const selMenu = document.getElementById('reg-menu');
  selMenu.innerHTML = '';
  menus.forEach(m => {
    selMenu.innerHTML += `<option value="${m.id}">${m.name}</option>`;
  });
}

// ─── 이미지 편집기 (붙여넣기/간단 마킹) ───
// ─────────────────────────────────────────────
// 이미지 편집기 (팝업, 도형/텍스트 이동, Ctrl+Z Undo)
// ─────────────────────────────────────────────
let imgEditor = {
  canvas: null,
  ctx: null,
  tool: 'select',
  color: '#ff0000',
  size: 4,
  baseImg: null,        // Image object
  baseDataUrl: '',      // original image dataUrl
  elements: [],         // overlay objects
  history: [],          // snapshots
  isDown: false,
  dragMode: null,       // 'draw' | 'move'
  start: {x:0,y:0},
  cur: {x:0,y:0},
  selectedId: null,
  offset: {x:0,y:0},    // for move
  tmpPath: null
};

function editorSetupOnce(){
  if(imgEditor.canvas) return;
  imgEditor.canvas = document.getElementById('ed-canvas');
  if(!imgEditor.canvas) return;
  imgEditor.ctx = imgEditor.canvas.getContext('2d');

  // controls
  document.getElementById('ed-tool').addEventListener('change', e => { imgEditor.tool = e.target.value; imgEditor.selectedId = null; editorRender(); });
  document.getElementById('ed-color').addEventListener('change', e => imgEditor.color = e.target.value);
  document.getElementById('ed-size').addEventListener('change', e => imgEditor.size = parseInt(e.target.value));

  // file load
  document.getElementById('ed-file').addEventListener('change', (e)=>{
    const f = e.target.files && e.target.files[0];
    if(!f) return;
    // 파일 크기 제한: 10MB
    const maxSize = 10 * 1024 * 1024;
    if(f.size > maxSize){
      alert(`파일 크기가 너무 큽니다. 최대 10MB까지 업로드 가능합니다.\n현재 파일 크기: ${(f.size / 1024 / 1024).toFixed(2)}MB`);
      e.target.value = '';
      return;
    }
    const r = new FileReader();
    r.onload = (ev)=> editorLoadBase(ev.target.result);
    r.readAsDataURL(f);
    e.target.value = '';
  });

  // mouse events
  imgEditor.canvas.addEventListener('mousedown', editorMouseDown);
  imgEditor.canvas.addEventListener('mousemove', editorMouseMove);
  window.addEventListener('mouseup', editorMouseUp);

  // paste + undo hotkey
  window.addEventListener('paste', editorOnPaste, true);
  window.addEventListener('keydown', editorOnKeyDown, true);

  // initial blank
  editorEnsureWhite();
  editorPushHistory();
}

function editorEnsureWhite(){
  if(!imgEditor.ctx) return;
  imgEditor.ctx.setTransform(1,0,0,1,0,0);
  imgEditor.ctx.fillStyle = '#ffffff';
  imgEditor.ctx.fillRect(0,0,imgEditor.canvas.width,imgEditor.canvas.height);
}

function openImageEditor(){
  editorSetupOnce();
  // 등록 폼에 저장된 이미지가 있으면 그걸 불러오고,
  // 없으면 항상 빈 캔버스로 시작(이전 작업 이력 제거)
  const cur = document.getElementById('reg-image-data')?.value || '';
  if (cur) {
    editorLoadBase(cur);
  } else {
    editorClearAll();
  }
  document.getElementById('modal-editor').classList.add('show');
  editorRender();
}

function closeImageEditor(){
  document.getElementById('modal-editor').classList.remove('show');
}

function clearRegImage(){
  document.getElementById('reg-image-data').value = '';
  document.getElementById('reg-image-preview').style.display = 'none';
  document.getElementById('reg-image-preview-img').src = '';
}

function editorClearAll(){
  editorSetupOnce();
  imgEditor.baseImg = null;
  imgEditor.baseDataUrl = '';
  imgEditor.elements = [];
  imgEditor.selectedId = null;
  imgEditor.history = [];
  editorEnsureWhite();
  editorPushHistory();
  editorRender();
}

function editorOnPaste(e){
  const modal = document.getElementById('modal-editor');
  if(!modal || !modal.classList.contains('show')) return;

  const items = (e.clipboardData && e.clipboardData.items) ? e.clipboardData.items : [];
  for(const it of items){
    if(it.type && it.type.indexOf('image') === 0){
      const file = it.getAsFile();
      const reader = new FileReader();
      reader.onload = (ev)=> editorLoadBase(ev.target.result);
      reader.readAsDataURL(file);
      e.preventDefault();
      return;
    }
  }
}

function editorOnKeyDown(e){
  const modal = document.getElementById('modal-editor');
  if(!modal || !modal.classList.contains('show')) return;

  if((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z'){
    e.preventDefault();
    editorUndo();
  }
}

function editorLoadBase(dataUrl){
  editorSetupOnce();
  const img = new Image();
  img.onload = ()=>{
    imgEditor.baseImg = img;
    imgEditor.baseDataUrl = dataUrl;
    imgEditor.elements = [];
    imgEditor.selectedId = null;
    imgEditor.history = [];
    editorPushHistory();
    editorRender();
    const hint = document.getElementById('ed-paste-hint');
    if(hint) hint.style.display = 'none';
  };
  img.src = dataUrl;
}

function editorCanvasPos(evt){
  const rect = imgEditor.canvas.getBoundingClientRect();
  const scaleX = imgEditor.canvas.width / rect.width;
  const scaleY = imgEditor.canvas.height / rect.height;
  return { x: (evt.clientX - rect.left) * scaleX, y: (evt.clientY - rect.top) * scaleY };
}

function genId(){
  return 'e' + Math.random().toString(36).slice(2,10);
}

function editorMouseDown(evt){
  const p = editorCanvasPos(evt);
  imgEditor.isDown = true;
  imgEditor.start = p;
  imgEditor.cur = p;

  if(imgEditor.tool === 'select'){
    const hit = editorHitTest(p.x, p.y);
    if(hit){
      imgEditor.selectedId = hit.id;
      imgEditor.dragMode = 'move';
      imgEditor.offset = { x: p.x - hit._hit.x, y: p.y - hit._hit.y };
    } else {
      imgEditor.selectedId = null;
      imgEditor.dragMode = null;
    }
    editorRender();
    return;
  }

  // drawing tools
  imgEditor.dragMode = 'draw';
  if(imgEditor.tool === 'pen'){
    imgEditor.tmpPath = { id: genId(), type:'path', color: imgEditor.color, size: imgEditor.size, points:[{x:p.x,y:p.y}] };
  } else if(imgEditor.tool === 'rect'){
    imgEditor.tmpPath = { id: genId(), type:'rect', color: imgEditor.color, size: imgEditor.size, x:p.x, y:p.y, w:0, h:0 };
  } else if(imgEditor.tool === 'arrow'){
    imgEditor.tmpPath = { id: genId(), type:'arrow', color: imgEditor.color, size: imgEditor.size, x1:p.x, y1:p.y, x2:p.x, y2:p.y };
  } else if(imgEditor.tool === 'check'){
    imgEditor.tmpPath = { id: genId(), type:'check', color: imgEditor.color, size: imgEditor.size, x1:p.x, y1:p.y, x2:p.x, y2:p.y };
  } else if(imgEditor.tool === 'text'){
    imgEditor.isDown = false;
    imgEditor.dragMode = null;
    const txt = prompt('추가할 텍스트를 입력하세요');
    if(txt){
      const el = { id: genId(), type:'text', color: imgEditor.color, size: Math.max(14, imgEditor.size*4), x:p.x, y:p.y, text: txt };
      imgEditor.elements.push(el);
      imgEditor.selectedId = el.id;
      editorPushHistory();
      editorRender();
    }
  }
}

function editorMouseMove(evt){
  if(!imgEditor.isDown) return;
  const p = editorCanvasPos(evt);
  imgEditor.cur = p;

  if(imgEditor.dragMode === 'move' && imgEditor.selectedId){
    const el = imgEditor.elements.find(x=>x.id===imgEditor.selectedId);
    if(el){
      const hx = p.x - imgEditor.offset.x;
      const hy = p.y - imgEditor.offset.y;
      editorMoveElement(el, hx, hy);
      editorRender(true);
    }
    return;
  }

  if(imgEditor.dragMode === 'draw' && imgEditor.tmpPath){
    const t = imgEditor.tmpPath;
    if(t.type === 'path'){
      t.points.push({x:p.x,y:p.y});
    } else if(t.type === 'rect'){
      t.w = p.x - imgEditor.start.x;
      t.h = p.y - imgEditor.start.y;
    } else if(t.type === 'arrow'){
      t.x2 = p.x; t.y2 = p.y;
    } else if(t.type === 'check'){
      t.x2 = p.x; t.y2 = p.y;
    }
    editorRender(true);
  }
}

function editorMouseUp(){
  if(!imgEditor.isDown) return;
  imgEditor.isDown = false;

  if(imgEditor.dragMode === 'move'){
    imgEditor.dragMode = null;
    editorPushHistory();
    editorRender();
    return;
  }

  if(imgEditor.dragMode === 'draw' && imgEditor.tmpPath){
    // commit
    imgEditor.elements.push(imgEditor.tmpPath);
    imgEditor.selectedId = imgEditor.tmpPath.id;
    imgEditor.tmpPath = null;
    imgEditor.dragMode = null;
    editorPushHistory();
    editorRender();
  }
}

function editorMoveElement(el, newX, newY){
  // newX/newY are "top-left" anchors for hit box
  if(el.type === 'rect'){
    el.x = newX; el.y = newY;
  } else if(el.type === 'text'){
    el.x = newX; el.y = newY;
  } else if(el.type === 'arrow'){
    const bb = editorBBox(el);
    const dx = newX - bb.x;
    const dy = newY - bb.y;
    el.x1 += dx; el.y1 += dy; el.x2 += dx; el.y2 += dy;
  } else if(el.type === 'check'){
    const bb = editorBBox(el);
    const dx = newX - bb.x;
    const dy = newY - bb.y;
    el.x1 += dx; el.y1 += dy; el.x2 += dx; el.y2 += dy;
  } else if(el.type === 'path'){
    const bb = editorBBox(el);
    const dx = newX - bb.x;
    const dy = newY - bb.y;
    el.points.forEach(pt=>{ pt.x += dx; pt.y += dy; });
  }
}

function editorBBox(el){
  if(el.type === 'rect'){
    const x = Math.min(el.x, el.x + el.w), y = Math.min(el.y, el.y + el.h);
    const w = Math.abs(el.w), h = Math.abs(el.h);
    return {x,y,w,h};
  }
  if(el.type === 'text'){
    // approximate
    const ctx = imgEditor.ctx;
    ctx.save();
    ctx.font = `${el.size}px Segoe UI, Malgun Gothic, sans-serif`;
    const w = ctx.measureText(el.text || '').width;
    ctx.restore();
    return {x: el.x, y: el.y - el.size, w: w, h: el.size*1.2};
  }
  if(el.type === 'arrow'){
    const x = Math.min(el.x1, el.x2), y = Math.min(el.y1, el.y2);
    const w = Math.abs(el.x2 - el.x1), h = Math.abs(el.y2 - el.y1);
    return {x, y, w, h};
  }
  if(el.type === 'check'){
    const x = Math.min(el.x1, el.x2), y = Math.min(el.y1, el.y2);
    const w = Math.abs(el.x2 - el.x1), h = Math.abs(el.y2 - el.y1);
    return {x, y, w, h};
  }
  if(el.type === 'path'){
    let minx=1e9,miny=1e9,maxx=-1e9,maxy=-1e9;
    el.points.forEach(p=>{ minx=Math.min(minx,p.x); miny=Math.min(miny,p.y); maxx=Math.max(maxx,p.x); maxy=Math.max(maxy,p.y); });
    if(minx===1e9) return {x:0,y:0,w:0,h:0};
    return {x:minx,y:miny,w:maxx-minx,h:maxy-miny};
  }
  return {x:0,y:0,w:0,h:0};
}

function editorHitTest(x,y){
  // iterate reverse (top-most last)
  for(let i=imgEditor.elements.length-1;i>=0;i--){
    const el = imgEditor.elements[i];
    const bb = editorBBox(el);
    // expand hit area for lines/paths
    const pad = Math.max(8, (el.size||4) * 2);
    const inBox = x >= bb.x-pad && x <= bb.x+bb.w+pad && y >= bb.y-pad && y <= bb.y+bb.h+pad;
    if(!inBox) continue;

    // refined checks
    if(el.type === 'rect' || el.type === 'text'){
      return Object.assign({}, el, {_hit:{x:bb.x,y:bb.y}});
    }
    if(el.type === 'arrow'){
      // distance to segment
      if(editorDistToSeg(x,y,el.x1,el.y1,el.x2,el.y2) <= pad) return Object.assign({}, el, {_hit:{x:bb.x,y:bb.y}});
    }
    if(el.type === 'check'){
      // treat bbox
      return Object.assign({}, el, {_hit:{x:bb.x,y:bb.y}});
    }
    if(el.type === 'path'){
      // quick: bbox already, accept
      return Object.assign({}, el, {_hit:{x:bb.x,y:bb.y}});
    }
  }
  return null;
}

function editorDistToSeg(px,py,x1,y1,x2,y2){
  const A = px-x1, B = py-y1, C = x2-x1, D = y2-y1;
  const dot = A*C + B*D;
  const len = C*C + D*D;
  let t = len ? dot/len : -1;
  t = Math.max(0, Math.min(1, t));
  const ex = x1 + t*C;
  const ey = y1 + t*D;
  const dx = px-ex, dy = py-ey;
  return Math.sqrt(dx*dx + dy*dy);
}

function editorDrawBase(){
  const ctx = imgEditor.ctx;
  const cw = imgEditor.canvas.width, ch = imgEditor.canvas.height;
  ctx.save();
  ctx.setTransform(1,0,0,1,0,0);
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0,0,cw,ch);

  if(imgEditor.baseImg){
    const img = imgEditor.baseImg;
    const ir = img.width / img.height;
    const cr = cw / ch;
    let dw, dh, dx, dy;
    if(ir > cr){ dw = cw; dh = cw/ir; dx = 0; dy = (ch-dh)/2; }
    else { dh = ch; dw = ch*ir; dy = 0; dx = (cw-dw)/2; }
    ctx.drawImage(img, dx, dy, dw, dh);
  }
  ctx.restore();
}

function editorDrawElement(el, isSelected){
  const ctx = imgEditor.ctx;
  ctx.save();
  ctx.lineWidth = el.size || imgEditor.size;
  ctx.strokeStyle = el.color || imgEditor.color;
  ctx.fillStyle = el.color || imgEditor.color;
  ctx.lineCap = 'round';
  ctx.lineJoin = 'round';

  if(el.type === 'path'){
    const pts = el.points || [];
    if(pts.length>0){
      ctx.beginPath();
      ctx.moveTo(pts[0].x, pts[0].y);
      for(let i=1;i<pts.length;i++) ctx.lineTo(pts[i].x, pts[i].y);
      ctx.stroke();
    }
  } else if(el.type === 'rect'){
    const bb = editorBBox(el);
    ctx.strokeRect(bb.x, bb.y, bb.w, bb.h);
  } else if(el.type === 'arrow'){
    editorStrokeArrow(ctx, el.x1, el.y1, el.x2, el.y2);
  } else if(el.type === 'check'){
    editorStrokeCheck(ctx, el.x1, el.y1, el.x2, el.y2);
  } else if(el.type === 'text'){
    ctx.font = `${el.size}px Segoe UI, Malgun Gothic, sans-serif`;
    ctx.fillText(el.text, el.x, el.y);
  }

  // selection box
  if(isSelected){
    const bb = editorBBox(el);
    ctx.save();
    ctx.setLineDash([6,4]);
    ctx.lineWidth = 2;
    ctx.strokeStyle = 'rgba(91,140,255,0.9)';
    ctx.strokeRect(bb.x-6, bb.y-6, bb.w+12, bb.h+12);
    ctx.restore();
  }

  ctx.restore();
}

function editorStrokeArrow(ctx,x1,y1,x2,y2){
  ctx.beginPath();
  ctx.moveTo(x1,y1);
  ctx.lineTo(x2,y2);
  ctx.stroke();
  // head
  const ang = Math.atan2(y2-y1, x2-x1);
  const headLen = Math.max(10, (imgEditor.size||4) * 3);
  const a1 = ang - Math.PI/7;
  const a2 = ang + Math.PI/7;
  ctx.beginPath();
  ctx.moveTo(x2,y2);
  ctx.lineTo(x2 - headLen*Math.cos(a1), y2 - headLen*Math.sin(a1));
  ctx.moveTo(x2,y2);
  ctx.lineTo(x2 - headLen*Math.cos(a2), y2 - headLen*Math.sin(a2));
  ctx.stroke();
}

function editorStrokeCheck(ctx,x1,y1,x2,y2){
  const bbx = Math.min(x1,x2), bby = Math.min(y1,y2);
  const bbw = Math.abs(x2-x1), bbh = Math.abs(y2-y1);
  const s = Math.max(12, Math.min(bbw, bbh));
  const cx = bbx + bbw*0.2;
  const cy = bby + bbh*0.55;
  ctx.beginPath();
  ctx.moveTo(cx, cy);
  ctx.lineTo(cx + s*0.25, cy + s*0.25);
  ctx.lineTo(cx + s*0.7, cy - s*0.35);
  ctx.stroke();
}

function editorRender(skipHints){
  editorSetupOnce();
  editorDrawBase();
  // draw committed elements
  imgEditor.elements.forEach(el=>{
    const sel = (imgEditor.selectedId === el.id);
    editorDrawElement(el, sel);
  });
  // draw temp element
  if(imgEditor.tmpPath){
    editorDrawElement(imgEditor.tmpPath, false);
  }
  if(!skipHints){
    const hint = document.getElementById('ed-paste-hint');
    if(hint){
      hint.style.display = (imgEditor.baseImg || imgEditor.elements.length>0) ? 'none' : 'block';
    }
  }
}

function editorSnapshot(){
  return {
    baseDataUrl: imgEditor.baseDataUrl,
    elements: JSON.parse(JSON.stringify(imgEditor.elements))
  };
}

function editorRestore(snap){
  imgEditor.elements = snap.elements || [];
  imgEditor.selectedId = null;
  imgEditor.tmpPath = null;
  imgEditor.dragMode = null;
  imgEditor.isDown = false;

  if(snap.baseDataUrl){
    const img = new Image();
    img.onload = ()=>{
      imgEditor.baseImg = img;
      imgEditor.baseDataUrl = snap.baseDataUrl;
      editorRender();
    };
    img.src = snap.baseDataUrl;
  } else {
    imgEditor.baseImg = null;
    imgEditor.baseDataUrl = '';
    editorRender();
  }
}

function editorPushHistory(){
  // keep last 50
  imgEditor.history.push(editorSnapshot());
  if(imgEditor.history.length > 50) imgEditor.history.shift();
}

function editorUndo(){
  editorSetupOnce();
  if(imgEditor.history.length <= 1) return;
  // pop current
  imgEditor.history.pop();
  const prev = imgEditor.history[imgEditor.history.length-1];
  editorRestore(prev);
}

function saveImageEditor(){
  editorSetupOnce();
  // export
  const dataUrl = imgEditor.canvas.toDataURL('image/png');
  document.getElementById('reg-image-data').value = dataUrl;
  document.getElementById('reg-image-preview').style.display = 'block';
  document.getElementById('reg-image-preview-img').src = dataUrl;
  closeImageEditor();
}

// ─── 등록 제출 ───

async function submitRegister() {
  const title = document.getElementById('reg-title').value.trim();
  if (!title) { alert('제목을 입력해주세요'); return; }

  const res = await POST('/api/records/add', {
    system_id: parseInt(document.getElementById('reg-system').value),
    menu_id: parseInt(document.getElementById('reg-menu').value),
    type: document.getElementById('reg-type').value,
    title: title,
    description: document.getElementById('reg-desc').value.trim(),
    reproduce_steps: (document.getElementById('reg-repro')?.value || '').trim(),
    priority: document.getElementById('reg-priority').value,
    created_at: (document.getElementById('reg-date').value || '').replace('T',' ') + ':00',
    image_data: document.getElementById('reg-image-data').value || '',
    file_name: document.getElementById('reg-file-name').value || '',
    file_data: document.getElementById('reg-file-data').value || ''
  });

  if (!res || res.error || res.success === false) {
    alert(res?.error || '등록에 실패했습니다.');
    return;
  }

  // 성공: 안내 → 팝업 닫기 → 화면 갱신
  alert('등록되었습니다.');
  closeModal('modal-register');

  // 다음 등록 시 이전 편집/첨부가 남지 않도록 초기화
  clearRegImage();
  try { editorClearAll(); } catch(e) {}
  document.getElementById('reg-file-name').value = '';
  document.getElementById('reg-file-data').value = '';
  document.getElementById('reg-file-preview').style.display = 'none';
  document.getElementById('reg-file-preview-name').textContent = '';
  const rf=document.getElementById('reg-file'); if(rf) rf.value='';

  // 목록/대시보드 즉시 반영
  await refreshView();
  try { renderDashboard(); } catch(e) {}
}

// ─── 상세 모달 ───
let currentDetailId = null;


async function openDetail(id) {
  currentDetailId = id;
  const records = await GET('/api/records');
  const r = records.find(rec => rec.id === id);
  if (!r) return;

    const role = String((currentUser && (currentUser.role||'')) || '').toLowerCase();
  const isAdmin = (role==='admin');
  const isDev = (role==='dev');
  const isAx = (role==='ax' || role==='user');
  const canAct = (currentUser && (isAdmin || isDev || isAx));
  const canDelete = isAdmin;
  const statusNow = r.status || '접수';

  let html = `
    <div class="detail-section">
      <label>시스템 · 메뉴</label>
      <div class="dval">${r.system_name} › ${r.menu_name}</div>
    </div>

    <div style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:14px;">
      ${r.issue_number ? `<span class="badge" style="background:var(--accent);color:#fff;font-weight:700;">#${r.issue_number}</span>` : ''}
      <span class="badge badge-type">${r.type}</span>
      <span class="badge ${statusNow==='접수'?'badge-progress':statusNow==='완료(개발사)'?'badge-done':'badge-hold'}">${statusNow}</span>
      <span style="color:var(--text-muted);font-size:12px;white-space:nowrap;">등록: ${(r.created_at||'').replace('T',' ').substring(0,16)}${r.created_by?(' · '+r.created_by):''}</span>
      <span style="color:var(--text-muted);font-size:12px;white-space:nowrap;">조치: ${r.action_by||'-'}</span>
    </div>

    <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px;">
      <div style="background:var(--bg-card);border:1px solid var(--border);border-radius:12px;padding:14px;">
        <div style="font-weight:900;margin-bottom:8px;">문제점</div>
        <div class="detail-section">
          <label>제목</label>
          <div class="dval" style="font-size:16px;font-weight:800;">${r.title}</div>
        </div>
        <div class="detail-section">
          <label>내용</label>
          <div class="dval-sub">${(r.description||'').replace(/</g,'&lt;')}</div>
        </div>
        <div class="detail-section">
          <label>재현절차</label>
          <div class="dval-sub">${(r.reproduce_steps||r.reproduction_steps||'-').replace(/</g,'&lt;')}</div>
        </div>
        ${(r.image_data)?`
          <div class="detail-section">
            <label>첨부 사진</label>
            <img class="detail-img" src="${r.image_data}" alt="첨부" style="cursor:zoom-in;" onclick="openImageViewer(this.src)">
          </div>`:''}
        ${(r.file_data && r.file_name)?`
          <div class="detail-section">
            <label>첨부 파일</label>
            <div class="dval"><a href="${r.file_data}" download="${r.file_name}" style="color:var(--accent);text-decoration:underline;">${r.file_name}</a></div>
          </div>`:''}
      </div>

      <div style="background:var(--bg-card);border:1px solid var(--border);border-radius:12px;padding:14px;">
        ${canAct ? `
          <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:6px;">
            <div style="font-weight:900;">조치 결과</div>
            <div class="status-pick status-pick-compact">
              <button class="status-btn ${statusNow==='접수'?'active':''}" data-status="접수" onclick="pickActionStatus('접수', this)">접수</button>
              <button class="status-btn ${statusNow==='검토중(개발사)'?'active':''}" data-status="검토중(개발사)" onclick="pickActionStatus('검토중(개발사)', this)">검토중(개발사)</button>
              <button class="status-btn ${statusNow==='완료(개발사)'?'active':''}" data-status="완료(개발사)" onclick="pickActionStatus('완료(개발사)', this)">완료(개발사)</button>
              ${isDev ? '' : `<button class="status-btn ${statusNow==='검증완료(AX)'?'active':''}" data-status="검증완료(AX)" onclick="pickActionStatus('검증완료(AX)', this)">검증완료(AX)</button>`}
            </div>
          </div>
          <div id="status-pick-feedback" style="margin-top:6px;color:var(--text-muted);font-size:12px;opacity:.75;">선택됨: ${statusNow}</div>
          <input type="hidden" id="detail-status" value="${statusNow}">

          <div class="form-row">
            <label>개발사 조치내용 <span class="req">*</span></label>
            <textarea id="detail-action" placeholder="조치내용을 작성하세요...">${r.action_taken || ''}</textarea>
          </div>

          <div class="form-row">
            <label>조치 결과 첨부(선택)</label>
            <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;">
              <label class="btn btn-secondary" style="padding:6px 12px;cursor:pointer;">
                🖼️ 이미지 업로드
                <input type="file" id="detail-action-img" accept="image/*" style="display:none;" onchange="onDetailActionImgChange(this.files[0])">
              </label>
              <label class="btn btn-secondary" style="padding:6px 12px;cursor:pointer;">
                📎 파일 업로드
                <input type="file" id="detail-action-file" style="display:none;" onchange="onDetailActionFileChange(this.files[0])">
              </label>
              <span style="color:var(--text-muted);font-size:12px;">조치 결과용 파일/이미지</span>
            </div>

            <input type="hidden" id="detail-action-image-data" value="${r.action_image_data||''}">
            <input type="hidden" id="detail-action-file-name" value="${r.action_file_name||''}">
            <input type="hidden" id="detail-action-file-data" value="${r.action_file_data||''}">

            <div id="detail-action-img-preview" style="margin-top:10px;display:${r.action_image_data?'block':'none'};">
              <img id="detail-action-img-preview-img" src="${r.action_image_data||''}" style="max-width:100%;max-height:180px;border-radius:8px;border:1px solid var(--border);background:#fff;cursor:zoom-in;" onclick="openImageViewer(this.src)">
            </div>
            <div id="detail-action-file-preview" style="margin-top:10px;display:${(r.action_file_data&&r.action_file_name)?'block':'none'};color:var(--text-muted);font-size:12px;">
              📎 <span id="detail-action-file-preview-name">${r.action_file_name||''}</span>
              ${(r.action_file_data&&r.action_file_name)?`<a class="btn btn-secondary" style="padding:4px 10px;margin-left:8px;display:inline-block;" href="${r.action_file_data}" download="${r.action_file_name}">다운로드</a>`:''}
            </div>
          </div>

          <div class="form-actions" style="justify-content:flex-end;">
            ${canDelete ? `<button class=\"btn btn-danger\" onclick=\"deleteRecord(${r.id})\">🗑️ 삭제</button>`:''}
            <button class="btn btn-primary" onclick="saveAction(${r.id})">💾 저장</button>
          </div>
        ` : `
          <div class="detail-section">
            <label>조치 상태</label>
            <div class="dval">${statusNow}</div>
          </div>
          <div class="detail-section">
            <label>개발사 조치내용 <span class="req">*</span></label>
            <div class="dval-sub" style="color:var(--status-done);background:rgba(76,175,122,0.08);padding:8px 10px;border-radius:6px;">${r.action_taken || '-'}</div>
          </div>
          ${r.action_image_data?`
            <div class="detail-section"><label>조치 이미지</label><img class="detail-img" src="${r.action_image_data}" style="cursor:zoom-in;" onclick="openImageViewer(this.src)"></div>`:''}
          ${(r.action_file_data && r.action_file_name)?`
            <div class="detail-section"><label>조치 파일</label><div class="dval"><a href="${r.action_file_data}" download="${r.action_file_name}" style="color:var(--accent);text-decoration:underline;">${r.action_file_name}</a></div></div>`:''}
        `}
      </div>
    </div>

    <div class="detail-section" style="margin-top:14px;">
      <label>수정 이력</label>
      <div class="dval-sub">등록: ${r.created_at} &nbsp·&nbsp 수정: ${r.updated_at}</div>
    </div>

    <div style="margin-top:24px;padding-top:24px;border-top:2px solid var(--border);">
      <div style="font-weight:900;font-size:15px;margin-bottom:14px;">변경 이력</div>
      <div id="history-timeline" style="max-height:200px;overflow-y:auto;margin-bottom:24px;"></div>
    </div>

    <div style="margin-top:24px;padding-top:24px;border-top:2px solid var(--border);">
      <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:14px;">
        <div style="font-weight:900;font-size:15px;">댓글</div>
        <div id="comments-count" style="color:var(--text-muted);font-size:12px;"></div>
      </div>

      <div id="comments-list" style="margin-bottom:14px;max-height:400px;overflow-y:auto;">
        <div style="text-align:center;padding:20px;color:var(--text-muted);font-size:12px;">댓글을 불러오는 중...</div>
      </div>

      <div style="background:var(--bg-card);border:1px solid var(--border);border-radius:8px;padding:12px;">
        <textarea id="comment-input" placeholder="댓글을 입력하세요..." style="width:100%;min-height:80px;background:var(--bg-input);border:1px solid var(--border);color:var(--text-primary);padding:8px 10px;border-radius:6px;font-size:13px;resize:vertical;font-family:inherit;"></textarea>
        <div style="display:flex;justify-content:flex-end;margin-top:8px;">
          <button class="btn btn-primary" style="padding:6px 14px;" onclick="addComment(${r.id})">댓글 등록</button>
        </div>
      </div>
    </div>
  `;

  document.getElementById('modal-detail-body').innerHTML = html;
  document.getElementById('modal-detail').classList.add('show');

  // 변경 이력 로드
  loadHistory(id);

  // 댓글 로드
  loadComments(id);
}

function pickActionStatus(status, btn){
  const hidden = document.getElementById('detail-status');
  if(hidden) hidden.value = status;

  // visual feedback: active button
  const wrap = document.querySelector('.status-pick');
  if(wrap){
    wrap.querySelectorAll('.status-btn').forEach(b=>b.classList.remove('active'));
  }
  if(btn && btn.classList) btn.classList.add('active');

  const fb = document.getElementById('status-pick-feedback');
  if(fb){
    fb.textContent = '선택됨: ' + status;
    fb.style.opacity = '1';
    setTimeout(()=>{ fb.style.opacity='0.75'; }, 800);
  }
}

function onDetailActionImgChange(file){
  if(!file) return;
  // 파일 크기 제한: 10MB
  const maxSize = 10 * 1024 * 1024;
  if(file.size > maxSize){
    alert(`파일 크기가 너무 큽니다. 최대 10MB까지 업로드 가능합니다.\n현재 파일 크기: ${(file.size / 1024 / 1024).toFixed(2)}MB`);
    const rf = document.getElementById('detail-action-img');
    if(rf) rf.value = '';
    return;
  }
  const reader = new FileReader();
  reader.onload = ()=>{
    document.getElementById('detail-action-image-data').value = reader.result || '';
    document.getElementById('detail-action-img-preview-img').src = reader.result || '';
    document.getElementById('detail-action-img-preview').style.display = 'block';
  };
  reader.readAsDataURL(file);
}
function onDetailActionFileChange(file){
  if(!file) return;
  // 파일 크기 제한: 10MB
  const maxSize = 10 * 1024 * 1024;
  if(file.size > maxSize){
    alert(`파일 크기가 너무 큽니다. 최대 10MB까지 업로드 가능합니다.\n현재 파일 크기: ${(file.size / 1024 / 1024).toFixed(2)}MB`);
    const rf = document.getElementById('detail-action-file');
    if(rf) rf.value = '';
    return;
  }
  const reader = new FileReader();
  reader.onload = ()=>{
    document.getElementById('detail-action-file-name').value = file.name || '';
    document.getElementById('detail-action-file-data').value = reader.result || '';
    document.getElementById('detail-action-file-preview-name').textContent = file.name || '';
    document.getElementById('detail-action-file-preview').style.display = 'block';
    document.getElementById('detail-action-file-preview').querySelector('a')?.remove();
    const a = document.createElement('a');
    a.className='btn btn-secondary';
    a.style.cssText='padding:4px 10px;margin-left:8px;display:inline-block;';
    a.href = reader.result || '';
    a.download = file.name || 'attachment';
    a.textContent='다운로드';
    document.getElementById('detail-action-file-preview').appendChild(a);
  };
  reader.readAsDataURL(file);
}

async function saveAction(id) {
  const action = (document.getElementById('detail-action')?.value || '').trim();
  const status = (document.getElementById('detail-status')?.value || '').trim();

  const aimg = document.getElementById('detail-action-image-data')?.value || '';
  const afn  = document.getElementById('detail-action-file-name')?.value || '';
  const afd  = document.getElementById('detail-action-file-data')?.value || '';

  if(!status){
    alert('조치 상태를 선택해주세요.');
    return;
  }

  const role = (currentUser && (currentUser.role||'') ) || '';
  const isDev = (role==='dev' || role==='DEV' || role==='지산 개발 담당자');
  // 개발사 권한: 완료(개발사) 저장 시 조치내용 필수
  if(isDev && status==='완료(개발사)' && !action){
    alert('조치내용은 필수입니다. (완료(개발사) 처리)');
    return;
  }

  await POST('/api/records/update', { 
    id: id, 
    status: status, 
    action_taken: action,
    action_image_data: aimg,
    action_file_name: afn,
    action_file_data: afd
  });

  closeModal('modal-detail');
  refreshView();
}

async function deleteRecord(id) {
  if (!confirm('이 항목을 삭제할 것인가요?')) return;
  await POST('/api/records/delete', { id: id });
  closeModal('modal-detail');
  refreshView();
  renderDashboard();
}

// ─── 댓글 관련 함수 ───
async function loadComments(recordId) {
  try {
    const comments = await GET('/api/comments?record_id=' + recordId);
    const listEl = document.getElementById('comments-list');
    const countEl = document.getElementById('comments-count');

    if (!listEl) return;

    if (countEl) {
      countEl.textContent = comments.length > 0 ? `총 ${comments.length}개` : '';
    }

    if (!comments || comments.length === 0) {
      listEl.innerHTML = '<div style="text-align:center;padding:20px;color:var(--text-muted);font-size:12px;">등록된 댓글이 없습니다.</div>';
      return;
    }

    let html = '';
    comments.forEach(c => {
      const isOwner = currentUser && currentUser.id === c.user_id;
      const isAdmin = currentUser && currentUser.role === 'admin';
      const canDelete = isOwner || isAdmin;

      html += `
        <div style="background:var(--bg-card);border:1px solid var(--border);border-radius:8px;padding:12px;margin-bottom:10px;">
          <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:6px;">
            <div style="display:flex;align-items:center;gap:8px;">
              <span style="font-weight:600;color:var(--text-primary);">${c.username}</span>
              <span style="color:var(--text-muted);font-size:11px;">${(c.created_at||'').replace('T',' ').substring(0,16)}</span>
            </div>
            ${canDelete ? `<button class="btn btn-danger" style="padding:4px 8px;font-size:11px;" onclick="deleteComment(${c.id}, ${recordId})">삭제</button>` : ''}
          </div>
          <div style="color:var(--text-primary);font-size:13px;white-space:pre-wrap;line-height:1.5;">${escapeHtml(c.content)}</div>
        </div>
      `;
    });

    listEl.innerHTML = html;
  } catch (e) {
    console.error('댓글 로드 실패:', e);
    const listEl = document.getElementById('comments-list');
    if (listEl) {
      listEl.innerHTML = '<div style="text-align:center;padding:20px;color:var(--text-muted);font-size:12px;">댓글을 불러올 수 없습니다.</div>';
    }
  }
}

async function addComment(recordId) {
  const input = document.getElementById('comment-input');
  if (!input) return;

  const content = input.value.trim();
  if (!content) {
    alert('댓글 내용을 입력해주세요.');
    return;
  }

  try {
    await POST('/api/comments/add', { record_id: recordId, content: content });
    input.value = '';
    await loadComments(recordId);
  } catch (e) {
    console.error('댓글 추가 실패:', e);
    alert('댓글 추가에 실패했습니다.');
  }
}

async function deleteComment(commentId, recordId) {
  if (!confirm('이 댓글을 삭제하시겠습니까?')) return;

  try {
    await POST('/api/comments/delete', { id: commentId });
    await loadComments(recordId);
  } catch (e) {
    console.error('댓글 삭제 실패:', e);
    alert('댓글 삭제에 실패했습니다.');
  }
}

// ─── 알림 관련 함수 ───
async function loadNotifications() {
  try {
    const data = await GET('/api/notifications');
    const unread = data.filter(n => !n.is_read).length;
    const badge = document.getElementById('notif-badge');
    badge.textContent = unread;
    badge.style.display = unread > 0 ? 'flex' : 'none';

    const html = data.map(n => `
      <div onclick="openNotification(${n.record_id}, ${n.id})" style="padding:12px;border-bottom:1px solid var(--border);cursor:pointer;background:${n.is_read ? 'transparent' : 'rgba(97,175,239,0.1)'};transition:background var(--transition);" onmouseover="this.style.background='var(--bg-hover)'" onmouseout="this.style.background='${n.is_read ? 'transparent' : 'rgba(97,175,239,0.1)'}'">
        <div style="font-size:12px;color:var(--text-secondary);">${n.created_at}</div>
        <div style="font-size:13px;color:var(--text-primary);margin-top:4px;">${n.message}</div>
        ${n.issue_number ? `<div style="font-size:11px;color:var(--accent);margin-top:2px;">#${n.issue_number}</div>` : ''}
      </div>
    `).join('');

    document.getElementById('notif-list').innerHTML = html || '<div style="padding:20px;text-align:center;color:var(--text-muted);">알림이 없습니다</div>';
  } catch (e) {
    console.error('알림 로드 실패:', e);
  }
}

function toggleNotifications() {
  const panel = document.getElementById('notif-panel');
  panel.style.display = panel.style.display === 'none' ? 'block' : 'none';
  if (panel.style.display === 'block') loadNotifications();
}

async function openNotification(recordId, notifId) {
  try {
    await POST('/api/notifications/read', {id: notifId});
    document.getElementById('notif-panel').style.display = 'none';
    // 해당 이력 상세보기 열기
    await openDetail(recordId);
    loadNotifications();
  } catch (e) {
    console.error('알림 처리 실패:', e);
  }
}

async function markAllRead() {
  try {
    await POST('/api/notifications/mark_all_read');
    loadNotifications();
  } catch (e) {
    console.error('알림 일괄 읽음 실패:', e);
  }
}

// ─── 변경 이력 관련 함수 ───
async function loadHistory(recordId) {
  try {
    const data = await GET(`/api/history?record_id=${recordId}`);
    const html = data.map(h => `
      <div style="display:flex;gap:10px;padding:8px;border-left:2px solid var(--accent);margin-left:10px;margin-bottom:8px;">
        <div style="font-size:11px;color:var(--text-muted);min-width:120px;">${h.created_at}</div>
        <div style="flex:1;">
          <div style="font-size:12px;color:var(--text-primary);font-weight:600;">${h.action}</div>
          ${h.old_value && h.new_value ? `<div style="font-size:11px;color:var(--text-secondary);margin-top:2px;">${h.old_value} → ${h.new_value}</div>` : ''}
          <div style="font-size:11px;color:var(--text-muted);margin-top:2px;">by ${h.username}</div>
        </div>
      </div>
    `).join('');

    document.getElementById('history-timeline').innerHTML = html || '<div style="padding:10px;color:var(--text-muted);font-size:12px;">변경 이력이 없습니다</div>';
  } catch (e) {
    console.error('변경 이력 로드 실패:', e);
    document.getElementById('history-timeline').innerHTML = '<div style="padding:10px;color:var(--text-muted);font-size:12px;">변경 이력을 불러올 수 없습니다</div>';
  }
}

// ─── 시스템/메뉴 추가·삭제 ───
function openAddSystem() { document.getElementById('modal-add-system').classList.add('show'); document.getElementById('input-sys-name').value = ''; }
function openAddMenu() {
  const sel = document.getElementById('add-menu-system');
  sel.innerHTML = '';
  state.systems.forEach(s => {
    sel.innerHTML += `<option value="${s.id}" ${s.id === state.selectedSystem ? 'selected' : ''}>${s.name}</option>`;
  });
  document.getElementById('modal-add-menu').classList.add('show');
  document.getElementById('input-menu-name').value = '';
}

async function submitAddSystem() {
  const name = document.getElementById('input-sys-name').value.trim();
  if (!name) return;
  const res = await POST('/api/systems/add', { name });
  if (res.error) { alert(res.error); return; }
  state.systems = res;
  closeModal('modal-add-system');
  renderSidebar();
  renderDashboard();
}

async function submitAddMenu() {
  const name = document.getElementById('input-menu-name').value.trim();
  const systemId = document.getElementById('add-menu-system') ? document.getElementById('add-menu-system').value : state.selectedSystem;
  if (!systemId) { alert('시스템을 먼저 선택해주세요'); return; }
  if (!name) return;

  const res = await POST('/api/menus/add', { system_id: systemId, name });
  if (res.error) { alert(res.error); return; }

  // 캐시 갱신(해당 시스템)
  state.menus[systemId] = await GET('/api/menus?system_id=' + systemId);

  closeModal('modal-add-menu');
  renderSidebar();
  refreshView();
}

async function deleteSystem(id) {
  if (!confirm('이 시스템과 모든 메뉴·이력을 삭제할 것인가요?')) return;
  state.systems = await POST('/api/systems/delete', { id });
  delete state.menus[id];
  state.selectedSystem = state.systems.length > 0 ? state.systems[0].id : null;
  state.selectedMenu = null;
  if (state.selectedSystem) state.menus[state.selectedSystem] = await GET('/api/menus?system_id=' + state.selectedSystem);
  renderSidebar();
  refreshView();
  renderDashboard();
}

async function deleteMenu(menuId, sysId) {
  if (!confirm('이 메뉴와 관련 이력을 삭제할 것인가요?')) return;
  state.menus[sysId] = await POST('/api/menus/delete', { id: menuId, system_id: sysId });
  if (state.selectedMenu === menuId) state.selectedMenu = null;
  renderSidebar();
  refreshView();
}

// ─── 모달 제어 ───
function closeModal(id) { document.getElementById(id).classList.remove('show'); }

document.querySelectorAll('.modal-overlay').forEach(el => {
  el.addEventListener('click', function(e) { if (e.target === el) el.classList.remove('show'); });
});

// ─── 테마 토글 ───
function toggleTheme() {
  document.body.classList.toggle('light-theme');
  const isLight = document.body.classList.contains('light-theme');
  document.getElementById('theme-label').textContent = isLight ? '☀️ 라이트' : '🌙 다크';
  localStorage.setItem('theme', isLight ? 'light' : 'dark');
}

// ─── START ───
(async function(){
  const me = await GET('/api/auth/me');
  if(me.user){
    currentUser = me.user;
    const ao=document.getElementById('auth-overlay'); if(ao){ao.parentNode.removeChild(ao);} 
    document.getElementById('app-layout').style.display = 'flex';
    applyRoleUI();
    document.getElementById('btn-admin').style.display = (currentUser.role==='admin') ? 'inline-flex' : 'none';
    await init();
  } else {
    document.getElementById('auth-overlay').style.display = 'flex';
    document.getElementById('app-layout').style.display = 'none';
  }
})();
</script>
</body>
</html>
"""

# ─────────────────────────────────────────────
# 실행
# ─────────────────────────────────────────────
if __name__ == "__main__":
    try:
        init_db()
        PORT = 5000
        server = HTTPServer(("", PORT), Handler)
        print("=" * 40)
        print("  운영 이력관리 시스템")
        print("=" * 40)
        print(f"  ✅ 서버 시작 → http://localhost:{PORT}")
        if 'HAS_OPENPYXL' in globals() and (not HAS_OPENPYXL):
            print("  ℹ openpyxl 미설치: 엑셀 기능은 CSV로 동작합니다")
        print("  🛑 종료: Ctrl + C")
        print("=" * 40)
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n🛑 서버 종료됨")
        try:
            server.shutdown()
        except Exception:
            pass
    except Exception:
        import traceback
        print("\n[오류] 실행 중 예외가 발생했습니다.")
        traceback.print_exc()
        try:
            input("\n엔터를 누르면 종료됩니다...")
        except Exception:
            pass
