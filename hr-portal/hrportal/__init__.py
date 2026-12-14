"""사내 인사포털 — 사원대장/급여대장 권한별 열람·다운로드 시스템."""
import os
from datetime import timedelta

from flask import Flask, g, redirect, render_template, request, session, url_for

from . import db, security
from .access import KINDS, LEVELS, SCOPES, cell_class, column_tag, fmt_value


def _env_bool(name, default=False):
    val = os.environ.get(name)
    if val is None:
        return default
    return val.strip().lower() in ("1", "true", "yes", "on")


def create_app(test_config=None):
    instance_path = (test_config or {}).get("INSTANCE_PATH") or os.environ.get("HRPORTAL_INSTANCE")
    app = Flask(
        __name__,
        instance_path=os.path.abspath(instance_path) if instance_path else None,
        instance_relative_config=True,
    )
    os.makedirs(app.instance_path, exist_ok=True)

    app.config.update(
        DATABASE=os.path.join(app.instance_path, "hrportal.db"),
        SECRET_KEY_FILE=os.path.join(app.instance_path, "secret_key"),
        DATA_KEY_FILE=os.path.join(app.instance_path, "data.key"),
        COMPANY_NAME=os.environ.get("HRPORTAL_COMPANY", "우리회사"),
        MAX_CONTENT_LENGTH=30 * 1024 * 1024,  # 업로드 최대 30MB
        PERMANENT_SESSION_LIFETIME=timedelta(
            minutes=int(os.environ.get("HRPORTAL_SESSION_MINUTES", "30"))
        ),
        SESSION_COOKIE_NAME="hrportal_session",
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        SESSION_COOKIE_SECURE=_env_bool("HRPORTAL_HTTPS"),
        LOGIN_MAX_FAILS=5,          # 연속 실패 허용 횟수
        LOGIN_LOCK_MINUTES=10,      # 잠금 시간(분)
        ALLOW_REMOTE_SETUP=_env_bool("HRPORTAL_ALLOW_REMOTE_SETUP"),
        TRUST_PROXY=_env_bool("HRPORTAL_TRUST_PROXY"),
    )
    # instance/config.py 가 있으면 덮어쓰기 (회사명, 잠금 정책 등)
    app.config.from_pyfile("config.py", silent=True)
    if test_config:
        app.config.update(test_config)

    app.config["SECRET_KEY"] = security.load_secret_key(app)

    if app.config["TRUST_PROXY"]:
        from werkzeug.middleware.proxy_fix import ProxyFix

        app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)

    db.init_app(app)
    security.init_app(app)

    app.before_request(_load_user)
    app.before_request(security.check_csrf)
    app.before_request(_force_password_change)

    app.jinja_env.filters["fmt"] = fmt_value
    app.jinja_env.filters["coltag"] = column_tag
    app.jinja_env.filters["cellclass"] = cell_class
    app.jinja_env.globals.update(
        KINDS=KINDS, SCOPES=SCOPES, LEVELS=LEVELS, ACTIONS=security.ACTIONS
    )

    from .views_admin import bp as admin_bp
    from .views_auth import bp as auth_bp
    from .views_portal import bp as portal_bp

    app.register_blueprint(auth_bp)
    app.register_blueprint(portal_bp)
    app.register_blueprint(admin_bp, url_prefix="/admin")

    for code in (400, 403, 404, 405, 413, 500):
        app.register_error_handler(code, _error_page)

    return app


def _load_user():
    g.user = None
    g.role = None
    if request.endpoint == "static":
        return None
    uid = session.get("uid")
    if not uid:
        return None
    conn = db.get_db()
    user = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
    # 비활성화·비밀번호 변경·로그아웃(다른 기기) 시 기존 세션 무효화
    if user is None or not user["is_active"] or user["session_nonce"] != session.get("nonce"):
        session.clear()
        return None
    g.user = user
    if user["role_id"]:
        g.role = conn.execute("SELECT * FROM roles WHERE id = ?", (user["role_id"],)).fetchone()
    return None


def _force_password_change():
    allowed = {"auth.password", "auth.logout", "static"}
    if g.get("user") and g.user["must_change_pw"] and request.endpoint not in allowed:
        return redirect(url_for("auth.password"))
    return None


ERROR_MESSAGES = {
    400: "잘못된 요청입니다.",
    403: "이 페이지에 접근할 권한이 없습니다.",
    404: "요청한 페이지나 자료를 찾을 수 없습니다.",
    405: "허용되지 않은 요청 방식입니다.",
    413: "업로드 파일이 너무 큽니다. (최대 30MB)",
    500: "서버 오류가 발생했습니다. 관리자에게 문의하세요.",
}


def _error_page(err):
    code = getattr(err, "code", 500) or 500
    detail = getattr(err, "description", "") if code == 400 else ""
    return (
        render_template("error.html", code=code, message=ERROR_MESSAGES.get(code, "오류"), detail=detail),
        code,
    )
