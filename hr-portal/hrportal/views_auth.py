"""로그인·로그아웃·비밀번호 변경·최초 관리자 생성."""
from datetime import datetime, timedelta

from flask import Blueprint, abort, current_app, flash, g, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

from .db import create_user, get_db, new_nonce, now_str
from .security import (audit, dummy_hash, is_local_request, login_required, password_problems,
                       safe_next)

bp = Blueprint("auth", __name__)


def _has_users(conn):
    return conn.execute("SELECT 1 FROM users LIMIT 1").fetchone() is not None


@bp.route("/login", methods=["GET", "POST"])
def login():
    conn = get_db()
    if not _has_users(conn):
        return redirect(url_for("auth.setup"))
    if g.user:
        return redirect(url_for("portal.home"))

    if request.method == "POST":
        emp_no = request.form.get("emp_no", "").strip()
        password = request.form.get("password", "")
        user = conn.execute("SELECT * FROM users WHERE emp_no = ?", (emp_no,)).fetchone() if emp_no else None
        cfg = current_app.config

        if user and user["locked_until"] and user["locked_until"] > now_str():
            audit("LOGIN_LOCKED", emp_no=user["emp_no"], user_name=user["name"])
            flash(
                f"로그인을 {cfg['LOGIN_MAX_FAILS']}회 연속 실패하여 계정이 잠겼습니다. "
                f"{user['locked_until'][11:16]} 이후 다시 시도하거나 인사팀에 잠금 해제를 요청하세요.",
                "error",
            )
            return render_template("login.html", emp_no=emp_no)

        if user is None:
            check_password_hash(dummy_hash(), password)
            ok = False
        else:
            ok = check_password_hash(user["password_hash"], password) and bool(user["is_active"])

        if not ok:
            detail = "계정 없음"
            if user is not None:
                fails = user["failed_count"] + 1
                locked = None
                detail = "비활성 계정" if not user["is_active"] else f"연속 {fails}회 실패"
                if fails >= cfg["LOGIN_MAX_FAILS"]:
                    locked = (datetime.now() + timedelta(minutes=cfg["LOGIN_LOCK_MINUTES"])).strftime(
                        "%Y-%m-%d %H:%M:%S")
                    detail += f" → {cfg['LOGIN_LOCK_MINUTES']}분 잠금"
                    fails = 0
                conn.execute("UPDATE users SET failed_count = ?, locked_until = ? WHERE id = ?",
                             (fails, locked, user["id"]))
            audit("LOGIN_FAIL", emp_no=emp_no[:50], user_name=user["name"] if user else "", detail=detail)
            flash("아이디 또는 비밀번호가 올바르지 않습니다.", "error")
            return render_template("login.html", emp_no=emp_no)

        session.clear()
        session.permanent = True
        session["uid"] = user["id"]
        session["nonce"] = user["session_nonce"]
        conn.execute("UPDATE users SET failed_count = 0, locked_until = NULL, last_login_at = ? WHERE id = ?",
                     (now_str(), user["id"]))
        g.user = user
        audit("LOGIN_OK")
        dest = safe_next(request.args.get("next"))
        return redirect(dest or url_for("portal.home"))

    return render_template("login.html", emp_no="")


@bp.route("/logout", methods=["POST"])
def logout():
    if g.user:
        audit("LOGOUT", commit=False)
        # 세션 식별값을 바꿔 이 계정으로 열려 있던 모든 세션을 무효화
        get_db().execute("UPDATE users SET session_nonce = ? WHERE id = ?", (new_nonce(), g.user["id"]))
        get_db().commit()
    session.clear()
    flash("로그아웃되었습니다.", "info")
    return redirect(url_for("auth.login"))


@bp.route("/password", methods=["GET", "POST"])
@login_required
def password():
    if request.method == "POST":
        current = request.form.get("current", "")
        new = request.form.get("new", "")
        confirm = request.form.get("confirm", "")
        errors = []
        if not check_password_hash(g.user["password_hash"], current):
            errors.append("현재 비밀번호가 올바르지 않습니다.")
        elif new != confirm:
            errors.append("새 비밀번호와 확인 값이 서로 다릅니다.")
        elif new == current:
            errors.append("현재 비밀번호와 다른 비밀번호를 사용하세요.")
        else:
            errors.extend(password_problems(new, g.user["emp_no"]))
        if errors:
            for e in errors:
                flash(e, "error")
        else:
            nonce = new_nonce()
            get_db().execute(
                "UPDATE users SET password_hash = ?, must_change_pw = 0, pw_changed_at = ?, session_nonce = ?"
                " WHERE id = ?",
                (generate_password_hash(new), now_str(), nonce, g.user["id"]),
            )
            session["nonce"] = nonce  # 현재 세션은 유지, 다른 곳의 세션은 로그아웃
            audit("PW_CHANGE")
            flash("비밀번호가 변경되었습니다.", "success")
            return redirect(url_for("portal.home"))
    return render_template("password.html", forced=bool(g.user["must_change_pw"]))


@bp.route("/setup", methods=["GET", "POST"])
def setup():
    """최초 1회: 관리자 계정 생성. 보안을 위해 서버 PC(localhost)에서만 접근 가능."""
    conn = get_db()
    if _has_users(conn):
        abort(404)
    if not (is_local_request() or current_app.config["ALLOW_REMOTE_SETUP"]):
        return render_template("setup.html", remote_blocked=True)

    form = {"emp_no": "", "name": ""}
    if request.method == "POST":
        form = {k: request.form.get(k, "").strip() for k in ("emp_no", "name", "department")}
        pw = request.form.get("password", "")
        errors = []
        if not form["emp_no"] or not form["name"]:
            errors.append("사번과 이름을 입력하세요.")
        if pw != request.form.get("confirm", ""):
            errors.append("비밀번호와 확인 값이 서로 다릅니다.")
        errors.extend(password_problems(pw, form["emp_no"]))
        if not errors:
            role = conn.execute("SELECT id FROM roles WHERE name = '인사관리자'").fetchone() or \
                conn.execute("SELECT id FROM roles ORDER BY id LIMIT 1").fetchone()
            uid = create_user(conn, form["emp_no"], form["name"], generate_password_hash(pw),
                              department=form.get("department", ""), role_id=role["id"] if role else None,
                              is_admin=True, must_change_pw=False)
            conn.execute("UPDATE users SET last_login_at = ? WHERE id = ?", (now_str(), uid))
            conn.commit()
            user = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
            session.clear()
            session.permanent = True
            session["uid"], session["nonce"] = user["id"], user["session_nonce"]
            g.user = user
            audit("SETUP", target=user["emp_no"])
            flash("관리자 계정이 만들어졌습니다. 먼저 사원대장을 업로드해 보세요.", "success")
            return redirect(url_for("admin.dashboard"))
        for e in errors:
            flash(e, "error")
    return render_template("setup.html", remote_blocked=False, form=form)
