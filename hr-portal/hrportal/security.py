"""인증·암호화·CSRF·접속기록."""
import hmac
import json
import os
import re
import secrets
import zlib
from functools import wraps
from urllib.parse import urlparse

from cryptography.fernet import Fernet
from flask import abort, current_app, g, redirect, request, session, url_for
from werkzeug.security import generate_password_hash

from .db import get_db, now_str

# 접속기록 행위 코드 → 화면 표시명
ACTIONS = {
    "LOGIN_OK": "로그인",
    "LOGIN_FAIL": "로그인 실패",
    "LOGIN_LOCKED": "잠긴 계정 로그인 시도",
    "LOGOUT": "로그아웃",
    "PW_CHANGE": "비밀번호 변경",
    "PW_RESET": "비밀번호 초기화",
    "SETUP": "최초 관리자 생성",
    "VIEW": "자료 조회",
    "DOWNLOAD": "자료 다운로드",
    "ADMIN_VIEW": "관리자 원본 조회",
    "ADMIN_DOWNLOAD": "관리자 원본 다운로드",
    "UPLOAD": "자료 업로드",
    "PUBLISH": "공개 설정 변경",
    "DELETE": "자료 삭제",
    "USER_CREATE": "사용자 생성",
    "USER_UPDATE": "사용자 수정",
    "USER_UNLOCK": "잠금 해제",
    "USER_BULK": "사용자 일괄 등록",
    "USER_SYNC": "사원대장 대조(계정 정리)",
    "ROLE_CREATE": "권한그룹 생성",
    "ROLE_UPDATE": "권한그룹 수정",
    "ROLE_DELETE": "권한그룹 삭제",
    "LOG_EXPORT": "접속기록 내보내기",
    "ACCESS_DENIED": "접근 거부",
}


# ---------------------------------------------------------------- 키 관리
def _read_or_create(path, factory):
    if os.path.exists(path):
        with open(path, "rb") as f:
            return f.read().strip()
    data = factory()
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    with os.fdopen(fd, "wb") as f:
        f.write(data)
    return data


def load_secret_key(app):
    env = os.environ.get("HRPORTAL_SECRET_KEY")
    if env:
        return env
    return _read_or_create(app.config["SECRET_KEY_FILE"], lambda: secrets.token_hex(32).encode()).decode()


class DataCipher:
    """업로드된 대장 데이터를 압축 후 Fernet(AES-128-CBC + HMAC-SHA256)으로 암호화."""

    def __init__(self, key: bytes):
        self._fernet = Fernet(key)

    def encrypt_obj(self, obj) -> bytes:
        raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        return self._fernet.encrypt(zlib.compress(raw, 6))

    def decrypt_obj(self, token: bytes):
        return json.loads(zlib.decompress(self._fernet.decrypt(token)).decode("utf-8"))


def cipher() -> DataCipher:
    return current_app.extensions["hrportal_cipher"]


def init_app(app):
    env_key = os.environ.get("HRPORTAL_DATA_KEY")
    key = env_key.encode() if env_key else _read_or_create(app.config["DATA_KEY_FILE"], Fernet.generate_key)
    app.extensions["hrportal_cipher"] = DataCipher(key)
    app.jinja_env.globals["csrf_token"] = csrf_token
    app.after_request(_security_headers)


# ---------------------------------------------------------------- 비밀번호
_DUMMY_HASH = None


def dummy_hash():
    """존재하지 않는 계정도 같은 시간만큼 검증하도록 (계정 존재 여부 노출 방지)."""
    global _DUMMY_HASH
    if _DUMMY_HASH is None:
        _DUMMY_HASH = generate_password_hash(secrets.token_hex(8))
    return _DUMMY_HASH


def password_problems(pw, emp_no=""):
    problems = []
    kinds = sum(
        bool(re.search(p, pw)) for p in (r"[a-z]", r"[A-Z]", r"[0-9]", r"[^A-Za-z0-9]")
    )
    if len(pw) > 64:
        problems.append("비밀번호는 64자 이하로 입력하세요.")
    if not ((kinds >= 3 and len(pw) >= 8) or (kinds >= 2 and len(pw) >= 10)):
        problems.append(
            "영문 대문자·소문자·숫자·특수문자 중 3종류 이상 조합 8자리 이상, "
            "또는 2종류 이상 조합 10자리 이상이어야 합니다."
        )
    if emp_no and emp_no.lower() in pw.lower():
        problems.append("비밀번호에 아이디(사번)를 포함할 수 없습니다.")
    if re.search(r"(.)\1\1\1", pw):
        problems.append("같은 문자를 4번 이상 연속해서 사용할 수 없습니다.")
    return problems


def generate_temp_password(length=12):
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789"  # 혼동되는 0/O, 1/l/I 제외
    while True:
        pw = "".join(secrets.choice(alphabet) for _ in range(length))
        if (re.search(r"[A-Z]", pw) and re.search(r"[a-z]", pw) and re.search(r"[0-9]", pw)
                and not password_problems(pw)):
            return pw


# ---------------------------------------------------------------- CSRF
def csrf_token():
    tok = session.get("_csrf")
    if not tok:
        tok = secrets.token_urlsafe(32)
        session["_csrf"] = tok
    return tok


def check_csrf():
    if request.method not in ("POST", "PUT", "PATCH", "DELETE"):
        return None
    sent = request.form.get("_csrf", "") or request.headers.get("X-CSRF-Token", "")
    tok = session.get("_csrf", "")
    if not tok or not sent or not hmac.compare_digest(sent, tok):
        abort(400, "보안 토큰이 만료되었거나 올바르지 않습니다. 페이지를 새로고침한 뒤 다시 시도하세요.")
    return None


# ---------------------------------------------------------------- 응답 헤더
def _security_headers(resp):
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("X-Frame-Options", "DENY")
    resp.headers.setdefault("Referrer-Policy", "same-origin")
    resp.headers.setdefault(
        "Content-Security-Policy",
        "default-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; "
        "frame-ancestors 'none'; form-action 'self'; base-uri 'self'",
    )
    if not request.path.startswith("/static/"):
        # 개인정보가 담긴 화면·파일이 브라우저/프록시 캐시에 남지 않도록
        resp.headers["Cache-Control"] = "no-store, max-age=0"
        resp.headers["Pragma"] = "no-cache"
    if current_app.config.get("SESSION_COOKIE_SECURE"):
        resp.headers.setdefault("Strict-Transport-Security", "max-age=31536000")
    return resp


# ---------------------------------------------------------------- 접근 제어
def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if g.get("user") is None:
            return redirect(url_for("auth.login", next=request.full_path.rstrip("?")))
        return view(*args, **kwargs)

    return wrapped


def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if g.get("user") is None:
            return redirect(url_for("auth.login", next=request.full_path.rstrip("?")))
        if not g.user["is_admin"]:
            audit("ACCESS_DENIED", target=request.path, detail="관리자 화면 접근 시도")
            abort(403)
        return view(*args, **kwargs)

    return wrapped


def safe_next(target):
    """로그인 후 이동 주소는 같은 사이트의 상대경로만 허용 (오픈 리다이렉트 방지)."""
    if not target:
        return None
    parsed = urlparse(target)
    if parsed.scheme or parsed.netloc or not target.startswith("/") or target.startswith("//"):
        return None
    if "\\" in target:
        return None
    return target


def client_ip():
    return request.remote_addr or ""


def is_local_request():
    return client_ip() in ("127.0.0.1", "::1", "::ffff:127.0.0.1")


# ---------------------------------------------------------------- 접속기록
def audit(action, target="", detail="", emp_no=None, user_name=None, commit=True):
    user = g.get("user")
    conn = get_db()
    conn.execute(
        "INSERT INTO audit_log (ts, emp_no, user_name, ip, action, target, detail) VALUES (?,?,?,?,?,?,?)",
        (
            now_str(),
            emp_no if emp_no is not None else (user["emp_no"] if user else ""),
            user_name if user_name is not None else (user["name"] if user else ""),
            client_ip(),
            action,
            str(target)[:300],
            str(detail)[:1000],
        ),
    )
    if commit:
        conn.commit()
