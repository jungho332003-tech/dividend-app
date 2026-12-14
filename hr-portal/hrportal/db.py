"""SQLite 저장소. 별도 DB 서버 없이 instance/hrportal.db 파일 하나로 동작합니다."""
import secrets
import sqlite3
from datetime import datetime

from flask import current_app, g

SCHEMA = """
CREATE TABLE IF NOT EXISTS roles (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    name         TEXT NOT NULL UNIQUE,
    description  TEXT NOT NULL DEFAULT '',
    emp_scope    TEXT NOT NULL DEFAULT 'none',  -- 사원대장 행 범위: none/self/dept/all
    emp_default  TEXT NOT NULL DEFAULT 'hide',  -- 사원대장 신규 컬럼 기본값: show/mask/hide
    pay_scope    TEXT NOT NULL DEFAULT 'none',  -- 급여대장 행 범위
    pay_default  TEXT NOT NULL DEFAULT 'hide',  -- 급여대장 신규 컬럼 기본값
    require_reason   INTEGER NOT NULL DEFAULT 1,  -- 다운로드 시 사유 입력 필수
    require_file_pw  INTEGER NOT NULL DEFAULT 0   -- 다운로드 파일에 열기 암호 필수
);

CREATE TABLE IF NOT EXISTS users (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    emp_no          TEXT NOT NULL UNIQUE COLLATE NOCASE,  -- 로그인 아이디(사번)
    name            TEXT NOT NULL DEFAULT '',
    department      TEXT NOT NULL DEFAULT '',
    managed_depts   TEXT NOT NULL DEFAULT '',  -- 쉼표 구분. 비어 있으면 소속 부서
    role_id         INTEGER REFERENCES roles(id) ON DELETE SET NULL,
    is_admin        INTEGER NOT NULL DEFAULT 0,
    is_active       INTEGER NOT NULL DEFAULT 1,
    password_hash   TEXT NOT NULL,
    must_change_pw  INTEGER NOT NULL DEFAULT 1,
    failed_count    INTEGER NOT NULL DEFAULT 0,
    locked_until    TEXT,
    session_nonce   TEXT NOT NULL,
    last_login_at   TEXT,
    pw_changed_at   TEXT,
    created_at      TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS column_perms (
    role_id      INTEGER NOT NULL REFERENCES roles(id) ON DELETE CASCADE,
    kind         TEXT NOT NULL,     -- employee / payroll
    column_name  TEXT NOT NULL,
    level        TEXT NOT NULL,     -- show / mask / hide
    PRIMARY KEY (role_id, kind, column_name)
);

CREATE TABLE IF NOT EXISTS datasets (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    kind             TEXT NOT NULL,             -- employee(사원대장) / payroll(급여대장)
    period           TEXT NOT NULL DEFAULT '',  -- 급여: YYYY-MM 귀속월 / 사원: 기준일
    title            TEXT NOT NULL,
    pay_date         TEXT,                      -- 급여 지급일
    notice           TEXT NOT NULL DEFAULT '',  -- 자료 목록·화면에 보여줄 안내문
    source_filename  TEXT NOT NULL,
    sheet_name       TEXT NOT NULL DEFAULT '',
    header_row       INTEGER NOT NULL DEFAULT 1,
    columns_json     TEXT NOT NULL,
    key_column       TEXT NOT NULL,
    dept_column      TEXT,
    name_column      TEXT,
    row_count        INTEGER NOT NULL,
    data_enc         BLOB NOT NULL,             -- 암호화된 행 데이터
    published        INTEGER NOT NULL DEFAULT 1,
    publish_at       TEXT,                      -- 공개 예약(YYYY-MM-DDTHH:MM)
    uploaded_by      TEXT NOT NULL,
    uploaded_at      TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS audit_log (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    ts         TEXT NOT NULL,
    emp_no     TEXT NOT NULL DEFAULT '',
    user_name  TEXT NOT NULL DEFAULT '',
    ip         TEXT NOT NULL DEFAULT '',
    action     TEXT NOT NULL,
    target     TEXT NOT NULL DEFAULT '',
    detail     TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_audit_ts ON audit_log(ts);
CREATE INDEX IF NOT EXISTS idx_audit_emp ON audit_log(emp_no);
CREATE INDEX IF NOT EXISTS idx_datasets_kind ON datasets(kind, period);
"""

# 최초 실행 시 만들어지는 기본 권한그룹(업무용 예시). 관리 화면에서 자유롭게 수정·추가·삭제할 수 있습니다.
DEFAULT_ROLES = [
    {
        "name": "인사관리자",
        "description": "인사·급여 담당자. 모든 대장의 전체 행·전체 컬럼",
        "emp_scope": "all", "emp_default": "show", "pay_scope": "all", "pay_default": "show",
        "require_reason": 0, "require_file_pw": 0,
    },
    {
        "name": "회계·재무",
        "description": "급여대장 전체(인건비 정산·결산용), 사원대장은 허용한 컬럼만. 주민번호·계좌는 기본 마스킹",
        "emp_scope": "all", "emp_default": "hide", "pay_scope": "all", "pay_default": "show",
        "require_reason": 1, "require_file_pw": 1,
    },
    {
        "name": "부서장",
        "description": "소속(관리) 부서 직원의 사원대장 중 허용한 컬럼만. 급여대장 접근 불가",
        "emp_scope": "dept", "emp_default": "hide", "pay_scope": "none", "pay_default": "hide",
        "require_reason": 1, "require_file_pw": 0,
    },
]

# 이전 버전 DB에 없는 컬럼 자동 추가
MIGRATIONS = [
    ("roles", "require_reason", "INTEGER NOT NULL DEFAULT 1"),
    ("roles", "require_file_pw", "INTEGER NOT NULL DEFAULT 0"),
]


def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def now_minute():
    """공개예약 비교용 (datetime-local 입력 형식과 동일)."""
    return datetime.now().strftime("%Y-%m-%dT%H:%M")


def new_nonce():
    return secrets.token_hex(16)


def _connect(path):
    conn = sqlite3.connect(path, timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def get_db():
    if "db" not in g:
        g.db = _connect(current_app.config["DATABASE"])
    return g.db


def close_db(_exc=None):
    conn = g.pop("db", None)
    if conn is not None:
        conn.close()


def init_db(path):
    conn = _connect(path)
    try:
        conn.execute("PRAGMA journal_mode = WAL")
        conn.executescript(SCHEMA)
        for table, column, ddl in MIGRATIONS:
            have = {r["name"] for r in conn.execute(f"PRAGMA table_info({table})")}
            if column not in have:
                conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {ddl}")
        if conn.execute("SELECT COUNT(*) FROM roles").fetchone()[0] == 0:
            for r in DEFAULT_ROLES:
                conn.execute(
                    "INSERT INTO roles (name, description, emp_scope, emp_default, pay_scope, pay_default,"
                    " require_reason, require_file_pw) VALUES (:name, :description, :emp_scope, :emp_default,"
                    " :pay_scope, :pay_default, :require_reason, :require_file_pw)",
                    r,
                )
        conn.commit()
    finally:
        conn.close()


def init_app(app):
    init_db(app.config["DATABASE"])
    app.teardown_appcontext(close_db)


def create_user(conn, emp_no, name, password_hash, *, department="", managed_depts="",
                role_id=None, is_admin=False, must_change_pw=True):
    cur = conn.execute(
        "INSERT INTO users (emp_no, name, department, managed_depts, role_id, is_admin, password_hash,"
        " must_change_pw, session_nonce, created_at) VALUES (?,?,?,?,?,?,?,?,?,?)",
        (emp_no, name, department, managed_depts, role_id, int(bool(is_admin)), password_hash,
         int(bool(must_change_pw)), new_nonce(), now_str()),
    )
    return cur.lastrowid
