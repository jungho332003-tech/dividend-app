"""관리자(인사팀) 화면: 업로드, 자료 관리, 사용자·권한그룹, 접속기록."""
import json
import re
from datetime import datetime

from flask import Blueprint, abort, flash, g, redirect, render_template, request, send_file, url_for
from werkzeug.security import generate_password_hash

from .access import (KINDS, LEVELS, SCOPES, column_levels, column_tag, compact, default_level, norm_key,
                     norm_text, role_scope)
from .db import create_user, get_db, new_nonce, now_minute, now_str
from .excel_io import ParseError, SheetSpec, build_workbook, build_xlsx, parse_upload
from .security import ACTIONS, admin_required, audit, cipher, generate_temp_password
from .views_portal import XLSX_MIME, current_employee_dataset, safe_filename

bp = Blueprint("admin", __name__)

_PERIOD_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_DT_RE = re.compile(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}")


@bp.before_request
@admin_required
def _guard():
    return None


def known_columns(conn, kind):
    """해당 종류의 모든 업로드 자료에 등장한 컬럼(최신 자료 순서 우선)."""
    seen, out = set(), []
    for r in conn.execute("SELECT columns_json FROM datasets WHERE kind = ? ORDER BY id DESC", (kind,)):
        for c in json.loads(r["columns_json"]):
            if c not in seen:
                seen.add(c)
                out.append(c)
    return out


def _roles(conn):
    return conn.execute("SELECT * FROM roles ORDER BY id").fetchall()


# ================================================================ 대시보드
@bp.route("/")
def dashboard():
    conn = get_db()
    now = now_str()
    stats = {
        "active": conn.execute("SELECT COUNT(*) FROM users WHERE is_active = 1").fetchone()[0],
        "admins": conn.execute("SELECT COUNT(*) FROM users WHERE is_active = 1 AND is_admin = 1").fetchone()[0],
        "locked": conn.execute("SELECT COUNT(*) FROM users WHERE locked_until > ?", (now,)).fetchone()[0],
        "no_role": conn.execute("SELECT COUNT(*) FROM users WHERE is_active = 1 AND role_id IS NULL").fetchone()[0],
        "never": conn.execute("SELECT COUNT(*) FROM users WHERE is_active = 1 AND last_login_at IS NULL").fetchone()[0],
        "payrolls": conn.execute("SELECT COUNT(*) FROM datasets WHERE kind = 'payroll'").fetchone()[0],
        "pending": conn.execute(
            "SELECT COUNT(*) FROM datasets WHERE kind = 'payroll' AND (published = 0 OR publish_at > ?)",
            (now_minute(),)).fetchone()[0],
        "missing": len(missing_user_ids(conn)),
    }
    emp_ds = current_employee_dataset(conn)
    latest_pay = conn.execute(
        "SELECT id, title, period, published, publish_at FROM datasets WHERE kind = 'payroll'"
        " ORDER BY period DESC, id DESC LIMIT 1").fetchone()

    # 권한 설정 점검: (1) 아무 컬럼도 안 보이는 그룹 (2) 다른 직원의 민감·개인정보가 '확인 없이' 기본값으로 공개 중
    perm_warnings = []
    for role in _roles(conn):
        for kind, label in KINDS.items():
            cols = known_columns(conn, kind)
            scope = role_scope(role, kind)
            if not cols or scope == "none":
                continue
            explicit = {r[0] for r in conn.execute(
                "SELECT column_name FROM column_perms WHERE role_id = ? AND kind = ?", (role["id"], kind))}
            levels = column_levels(conn, role, kind, cols)
            if all(v == "hide" for v in levels.values()):
                perm_warnings.append({"role": role, "text": f"{label}: 보이는 컬럼이 하나도 없습니다"})
            elif scope != "self":
                risky = [c for c in cols if c not in explicit and column_tag(c) and levels[c] == "show"]
                if risky:
                    perm_warnings.append({"role": role, "text": f"{label}: 민감·개인정보 컬럼 {len(risky)}개"
                                          f"({', '.join(risky[:4])}{' 외' if len(risky) > 4 else ''})가 "
                                          "기본값(표시)으로 공개 중 — 의도한 것이면 저장해 확정하세요"})
    logs = conn.execute("SELECT * FROM audit_log ORDER BY id DESC LIMIT 12").fetchall()
    return render_template("admin/dashboard.html", stats=stats, emp_ds=emp_ds, latest_pay=latest_pay,
                           perm_warnings=perm_warnings, logs=logs)


# ================================================================ 업로드
@bp.route("/upload", methods=["GET", "POST"])
def upload():
    conn = get_db()
    form = {"kind": request.args.get("kind", "payroll"), "period": datetime.now().strftime("%Y-%m"),
            "base_date": datetime.now().strftime("%Y-%m-%d"), "publish": "now"}
    if request.method == "POST":
        form = {k: request.form.get(k, "").strip() for k in
                ("kind", "period", "base_date", "title", "pay_date", "notice", "publish", "publish_at",
                 "sheet", "header_row", "key_column", "dept_column", "replace")}
        try:
            ds_id = _handle_upload(conn, form)
        except ParseError as exc:
            flash(str(exc), "error")
        else:
            return redirect(url_for("admin.dataset_detail", ds_id=ds_id))
    return render_template("admin/upload.html", form=form)


def _handle_upload(conn, form):
    kind = form["kind"]
    if kind not in KINDS:
        raise ParseError("자료 종류를 선택하세요.")
    f = request.files.get("file")
    if not f or not f.filename:
        raise ParseError("업로드할 파일을 선택하세요.")
    data = f.read()
    if not data:
        raise ParseError("빈 파일입니다.")

    if kind == "payroll":
        period = form["period"]
        if not _PERIOD_RE.match(period):
            raise ParseError("귀속월을 YYYY-MM 형식으로 입력하세요.")
        default_title = f"{period[:4]}년 {int(period[5:])}월 급여대장"
    else:
        period = form["base_date"] or datetime.now().strftime("%Y-%m-%d")
        if not _DATE_RE.match(period):
            raise ParseError("기준일을 YYYY-MM-DD 형식으로 입력하세요.")
        default_title = f"사원대장 ({period} 기준)"
    title = form["title"][:100] or default_title
    pay_date = form["pay_date"] if kind == "payroll" and _DATE_RE.match(form["pay_date"]) else None

    published, publish_at = 1, None
    if form["publish"] == "hold":
        published = 0
    elif form["publish"] == "later":
        if not _DT_RE.match(form["publish_at"]):
            raise ParseError("공개 예약 일시를 입력하세요.")
        publish_at = form["publish_at"][:16]

    header_row = None
    if form["header_row"]:
        if not form["header_row"].isdigit():
            raise ParseError("헤더 행 번호는 숫자로 입력하세요.")
        header_row = int(form["header_row"])

    existing = None
    if kind == "payroll":
        existing = conn.execute("SELECT id FROM datasets WHERE kind = 'payroll' AND period = ? AND title = ?",
                                (period, title)).fetchone()
        if existing and not form["replace"]:
            raise ParseError(f"'{title}'이(가) 이미 있습니다. 덮어쓰려면 '같은 제목의 기존 자료 교체'를 체크하세요.")

    table = parse_upload(data, f.filename, sheet=form["sheet"] or None, header_row=header_row,
                         key_column=form["key_column"] or None, dept_column=form["dept_column"] or None)

    before = set(known_columns(conn, kind))
    cur = conn.execute(
        "INSERT INTO datasets (kind, period, title, pay_date, notice, source_filename, sheet_name, header_row,"
        " columns_json, key_column, dept_column, name_column, row_count, data_enc, published, publish_at,"
        " uploaded_by, uploaded_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (kind, period, title, pay_date, form["notice"][:1000], f.filename[:200], table.sheet_name,
         table.header_row, json.dumps(table.columns, ensure_ascii=False), table.key_column, table.dept_column,
         table.name_column, len(table.rows), cipher().encrypt_obj(table.rows), published, publish_at,
         g.user["emp_no"], now_str()),
    )
    if existing:
        conn.execute("DELETE FROM datasets WHERE id = ?", (existing["id"],))
    audit("UPLOAD", target=title,
          detail=f"{f.filename} · 시트 '{table.sheet_name}' {table.header_row}행 머리글 · "
                 f"{len(table.rows)}행 {len(table.columns)}열{' · 기존 자료 교체' if existing else ''}")

    flash(f"'{title}' 업로드 완료: {len(table.rows):,}행, {len(table.columns)}개 컬럼 "
          f"(사번 컬럼: {table.key_column}, 부서 컬럼: {table.dept_column or '없음'})", "success")
    if table.skipped_rows:
        flash(f"반복된 머리글 행 {table.skipped_rows}개는 제외했습니다.", "info")
    new_cols = [c for c in table.columns if c not in before]
    if before and new_cols:
        flash(f"새 컬럼 {len(new_cols)}개({', '.join(new_cols[:8])}{' 외' if len(new_cols) > 8 else ''})가 "
              "추가되어 각 권한그룹의 기본값이 적용됩니다. 권한그룹 화면에서 확인하세요.", "warning")
    return cur.lastrowid


# ================================================================ 자료 관리
@bp.route("/datasets")
def datasets():
    conn = get_db()
    rows = conn.execute(
        "SELECT id, kind, period, title, pay_date, row_count, published, publish_at, uploaded_by, uploaded_at,"
        " source_filename FROM datasets ORDER BY kind, period DESC, id DESC").fetchall()
    cur = current_employee_dataset(conn)
    return render_template("admin/datasets.html", rows=rows, current_emp_id=cur["id"] if cur else None,
                           now=now_minute())


def _dataset_or_404(ds_id):
    ds = get_db().execute("SELECT * FROM datasets WHERE id = ?", (ds_id,)).fetchone()
    if ds is None:
        abort(404)
    return ds


@bp.route("/datasets/<int:ds_id>")
def dataset_detail(ds_id):
    conn = get_db()
    ds = _dataset_or_404(ds_id)
    columns = json.loads(ds["columns_json"])
    rows = cipher().decrypt_obj(ds["data_enc"])
    preview = rows[:20]
    audit("ADMIN_VIEW", target=ds["title"], detail=f"미리보기 {len(preview)}행")

    # 권한그룹별로 이 자료가 어떻게 보이는지 요약
    summary = []
    for role in _roles(conn):
        levels = column_levels(conn, role, ds["kind"], columns)
        summary.append({
            "role": role, "scope": role_scope(role, ds["kind"]),
            "show": sum(1 for v in levels.values() if v == "show"),
            "mask": sum(1 for v in levels.values() if v == "mask"),
            "hide": sum(1 for v in levels.values() if v == "hide"),
        })
    return render_template("admin/dataset_detail.html", ds=ds, columns=columns, preview=preview,
                           summary=summary, now=now_minute())


@bp.route("/datasets/<int:ds_id>/publish", methods=["POST"])
def dataset_publish(ds_id):
    ds = _dataset_or_404(ds_id)
    action = request.form.get("action")
    conn = get_db()
    if action == "now":
        conn.execute("UPDATE datasets SET published = 1, publish_at = NULL WHERE id = ?", (ds_id,))
        msg = "즉시 공개"
    elif action == "hold":
        conn.execute("UPDATE datasets SET published = 0, publish_at = NULL WHERE id = ?", (ds_id,))
        msg = "비공개"
    elif action == "later" and _DT_RE.match(request.form.get("publish_at", "")):
        at = request.form["publish_at"][:16]
        conn.execute("UPDATE datasets SET published = 1, publish_at = ? WHERE id = ?", (at, ds_id))
        msg = f"공개 예약 {at.replace('T', ' ')}"
    else:
        flash("공개 설정 값을 확인하세요.", "error")
        return redirect(url_for("admin.dataset_detail", ds_id=ds_id))
    audit("PUBLISH", target=ds["title"], detail=msg)
    flash(f"'{ds['title']}' → {msg}", "success")
    if request.form.get("back") == "list":
        return redirect(url_for("admin.datasets"))
    return redirect(url_for("admin.dataset_detail", ds_id=ds_id))


@bp.route("/datasets/<int:ds_id>/delete", methods=["POST"])
def dataset_delete(ds_id):
    ds = _dataset_or_404(ds_id)
    get_db().execute("DELETE FROM datasets WHERE id = ?", (ds_id,))
    audit("DELETE", target=ds["title"], detail=f"{ds['row_count']}행 · 원본 {ds['source_filename']}")
    flash(f"'{ds['title']}'을(를) 삭제했습니다.", "success")
    return redirect(url_for("admin.datasets"))


@bp.route("/datasets/<int:ds_id>/download")
def dataset_download(ds_id):
    ds = _dataset_or_404(ds_id)
    columns = json.loads(ds["columns_json"])
    rows = cipher().decrypt_obj(ds["data_enc"])
    stamp = datetime.now()
    who = f"{g.user['name']}({g.user['emp_no']})"
    buf = build_xlsx(ds["title"], f"원본 전체 · 다운로드: {who} · {stamp:%Y-%m-%d %H:%M} · 대외비",
                     columns, rows, footer=f"{who} 다운로드 {stamp:%Y-%m-%d %H:%M}")
    audit("ADMIN_DOWNLOAD", target=ds["title"], detail=f"원본 {len(rows)}행 {len(columns)}열")
    return send_file(buf, mimetype=XLSX_MIME, as_attachment=True,
                     download_name=safe_filename(f"{ds['title']}_원본_{stamp:%Y%m%d}.xlsx"))


# ================================================================ 사용자
@bp.route("/users")
def users():
    conn = get_db()
    q = request.args.get("q", "").strip()
    role_id = request.args.get("role", "")
    status = request.args.get("status", "")
    sql = ("SELECT u.*, r.name AS role_name FROM users u LEFT JOIN roles r ON r.id = u.role_id WHERE 1=1")
    params = []
    if q:
        sql += " AND (u.emp_no LIKE ? OR u.name LIKE ? OR u.department LIKE ?)"
        params += [f"%{q}%"] * 3
    if role_id == "none":
        sql += " AND u.role_id IS NULL"
    elif role_id.isdigit():
        sql += " AND u.role_id = ?"
        params.append(int(role_id))
    if status == "active":
        sql += " AND u.is_active = 1"
    elif status == "inactive":
        sql += " AND u.is_active = 0"
    elif status == "locked":
        sql += " AND u.locked_until > ?"
        params.append(now_str())
    elif status == "admin":
        sql += " AND u.is_admin = 1"
    sql += " ORDER BY u.is_active DESC, u.emp_no"
    rows = conn.execute(sql, params).fetchall()
    missing = missing_user_ids(conn)
    if status == "missing":
        rows = [r for r in rows if r["id"] in missing]
    return render_template("admin/users.html", rows=rows, roles=_roles(conn), q=q, role_id=role_id,
                           status=status, now=now_str(), missing=missing)


def _valid_role_id(value):
    if not str(value or "").isdigit():
        return None
    row = get_db().execute("SELECT id FROM roles WHERE id = ?", (int(value),)).fetchone()
    return row["id"] if row else None


def _user_form():
    return {
        "emp_no": request.form.get("emp_no", "").strip(),
        "name": request.form.get("name", "").strip(),
        "department": norm_text(request.form.get("department", "")),
        "managed_depts": ", ".join(d for d in (norm_text(x) for x in request.form.get("managed_depts", "").split(","))
                                   if d),
        "role_id": _valid_role_id(request.form.get("role_id")),
        "is_admin": 1 if request.form.get("is_admin") else 0,
        "is_active": 1 if request.form.get("is_active") else 0,
    }


@bp.route("/users/new", methods=["GET", "POST"])
def user_new():
    conn = get_db()
    form = {"emp_no": "", "name": "", "department": "", "managed_depts": "", "role_id": None,
            "is_admin": 0, "is_active": 1}
    if request.method == "POST":
        form = _user_form()
        if not form["emp_no"] or not form["name"]:
            flash("사번과 이름은 필수입니다.", "error")
        elif conn.execute("SELECT 1 FROM users WHERE emp_no = ?", (form["emp_no"],)).fetchone():
            flash("이미 등록된 사번입니다.", "error")
        else:
            temp = generate_temp_password()
            create_user(conn, form["emp_no"], form["name"], generate_password_hash(temp),
                        department=form["department"], managed_depts=form["managed_depts"],
                        role_id=form["role_id"], is_admin=form["is_admin"])
            audit("USER_CREATE", target=form["emp_no"], detail=f"{form['name']} / {form['department']}")
            return render_template("admin/issued_passwords.html", title="사용자 등록 완료",
                                   issued=[{"emp_no": form["emp_no"], "name": form["name"],
                                            "department": form["department"], "password": temp}])
    return render_template("admin/user_form.html", form=form, user=None, roles=_roles(conn))


def _user_or_404(uid):
    u = get_db().execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
    if u is None:
        abort(404)
    return u


@bp.route("/users/<int:uid>", methods=["GET", "POST"])
def user_edit(uid):
    conn = get_db()
    user = _user_or_404(uid)
    form = dict(user)
    if request.method == "POST":
        form = _user_form()
        form["emp_no"] = user["emp_no"]
        other_admins = conn.execute(
            "SELECT COUNT(*) FROM users WHERE is_admin = 1 AND is_active = 1 AND id != ?", (uid,)).fetchone()[0]
        if not form["name"]:
            flash("이름은 필수입니다.", "error")
        elif user["is_admin"] and (not form["is_admin"] or not form["is_active"]) and other_admins == 0:
            flash("활성 관리자가 최소 1명은 있어야 합니다.", "error")
        elif uid == g.user["id"] and (not form["is_admin"] or not form["is_active"]):
            flash("본인의 관리자 권한이나 계정을 직접 해제할 수 없습니다.", "error")
        else:
            nonce = user["session_nonce"] if form["is_active"] else new_nonce()
            conn.execute(
                "UPDATE users SET name = ?, department = ?, managed_depts = ?, role_id = ?, is_admin = ?,"
                " is_active = ?, session_nonce = ? WHERE id = ?",
                (form["name"], form["department"], form["managed_depts"], form["role_id"], form["is_admin"],
                 form["is_active"], nonce, uid))
            changes = [f"{label}: {user[k] or '-'} → {form[k] or '-'}" for k, label in
                       (("name", "이름"), ("department", "부서"), ("managed_depts", "관리부서"),
                        ("role_id", "권한그룹ID"), ("is_admin", "관리자"), ("is_active", "활성"))
                       if (user[k] or "") != (form[k] or "")]
            audit("USER_UPDATE", target=user["emp_no"], detail="; ".join(changes) or "변경 없음")
            flash("저장했습니다.", "success")
            return redirect(url_for("admin.users"))
    return render_template("admin/user_form.html", form=form, user=user, roles=_roles(conn), now=now_str())


@bp.route("/users/<int:uid>/reset", methods=["POST"])
def user_reset(uid):
    user = _user_or_404(uid)
    temp = generate_temp_password()
    get_db().execute(
        "UPDATE users SET password_hash = ?, must_change_pw = 1, failed_count = 0, locked_until = NULL,"
        " session_nonce = ? WHERE id = ?", (generate_password_hash(temp), new_nonce(), uid))
    audit("PW_RESET", target=user["emp_no"], detail=user["name"])
    return render_template("admin/issued_passwords.html", title="비밀번호 초기화",
                           issued=[{"emp_no": user["emp_no"], "name": user["name"],
                                    "department": user["department"], "password": temp}])


@bp.route("/users/<int:uid>/unlock", methods=["POST"])
def user_unlock(uid):
    user = _user_or_404(uid)
    get_db().execute("UPDATE users SET failed_count = 0, locked_until = NULL WHERE id = ?", (uid,))
    audit("USER_UNLOCK", target=user["emp_no"], detail=user["name"])
    flash(f"{user['name']}({user['emp_no']}) 계정 잠금을 해제했습니다.", "success")
    return redirect(url_for("admin.user_edit", uid=uid))


# ================================================================ 업무 담당자 일괄 등록
BULK_ROLE_CANDIDATES = ("권한그룹", "권한", "역할", "role")
BULK_MANAGED_CANDIDATES = ("관리부서", "담당부서", "열람부서")
BULK_COLUMNS = ["사번", "성명", "부서", "권한그룹", "관리부서"]


def _find_col(columns, candidates):
    wanted = {compact(c) for c in candidates}
    return next((i for i, n in enumerate(columns) if compact(n) in wanted), None)


def _apply_bulk(conn, table, roles, default_role, update_existing):
    cols = table.columns
    k_i = cols.index(table.key_column)
    n_i = cols.index(table.name_column) if table.name_column else None
    d_i = cols.index(table.dept_column) if table.dept_column else None
    r_i = _find_col(cols, BULK_ROLE_CANDIDATES)
    m_i = _find_col(cols, BULK_MANAGED_CANDIDATES)
    role_by_name = {compact(r["name"]): r for r in roles}
    role_names = {r["id"]: r["name"] for r in roles}
    existing = {norm_key(u["emp_no"]): u for u in conn.execute("SELECT * FROM users")}
    issued, skipped, updated, seen = [], [], [], set()

    for row in table.rows:
        emp_no = norm_text(row[k_i])
        if not emp_no or norm_key(emp_no) in seen:
            continue
        seen.add(norm_key(emp_no))
        name = norm_text(row[n_i]) if n_i is not None else ""
        dept = norm_text(row[d_i]) if d_i is not None else ""
        managed = ", ".join(d for d in (norm_text(x) for x in str(row[m_i] or "").split(",")) if d) \
            if m_i is not None else None
        role_txt = norm_text(row[r_i]) if r_i is not None else ""
        if role_txt:
            role = role_by_name.get(compact(role_txt))
            if role is None:
                skipped.append({"emp_no": emp_no, "name": name, "reason": f"없는 권한그룹 '{role_txt}'"})
                continue
            role_id = role["id"]
        else:
            role_id = default_role

        user = existing.get(norm_key(emp_no))
        if user is not None:
            if not update_existing:
                skipped.append({"emp_no": emp_no, "name": name, "reason": "이미 등록된 사번"})
                continue
            conn.execute(
                "UPDATE users SET name = ?, department = ?, managed_depts = ?, role_id = ? WHERE id = ?",
                (name or user["name"], dept or user["department"],
                 user["managed_depts"] if managed is None else managed,
                 role_id or user["role_id"], user["id"]))
            updated.append(emp_no)
            continue
        if not name:
            skipped.append({"emp_no": emp_no, "name": "", "reason": "성명 없음"})
            continue
        temp = generate_temp_password()
        create_user(conn, emp_no, name, generate_password_hash(temp), department=dept,
                    managed_depts=managed or "", role_id=role_id)
        issued.append({"emp_no": emp_no, "name": name, "department": dept,
                       "role": role_names.get(role_id, "(미지정)"), "password": temp})
    return {"issued": issued, "skipped": skipped, "updated": updated}


@bp.route("/users/bulk", methods=["GET", "POST"])
def user_bulk():
    conn = get_db()
    roles = _roles(conn)
    if request.method == "POST":
        f = request.files.get("file")
        try:
            if not f or not f.filename:
                raise ParseError("등록할 명단 파일을 선택하세요.")
            table = parse_upload(f.read(), f.filename)
        except ParseError as exc:
            flash(str(exc), "error")
            return render_template("admin/user_bulk.html", roles=roles, columns=BULK_COLUMNS)
        res = _apply_bulk(conn, table, roles, _valid_role_id(request.form.get("default_role")),
                          bool(request.form.get("update_existing")))
        audit("USER_BULK", target=f.filename,
              detail=f"신규 {len(res['issued'])} · 갱신 {len(res['updated'])} · 제외 {len(res['skipped'])}")
        flash(f"일괄 등록: 신규 {len(res['issued'])}명, 기존 정보 갱신 {len(res['updated'])}명, "
              f"제외 {len(res['skipped'])}명", "success" if not res["skipped"] else "warning")
        if not res["issued"] and not res["skipped"]:
            return redirect(url_for("admin.users"))
        return render_template("admin/issued_passwords.html", title="업무 담당자 일괄 등록 결과",
                               issued=res["issued"], skipped=res["skipped"])
    return render_template("admin/user_bulk.html", roles=roles, columns=BULK_COLUMNS)


@bp.route("/users/bulk/template")
def user_bulk_template():
    roles = _roles(get_db())
    buf = build_workbook([
        SheetSpec("담당자명단", "업무 담당자 등록 명단",
                  "사번·성명 필수 / 권한그룹은 ‘권한그룹목록’ 시트의 이름 그대로(비우면 등록 화면에서 고른 기본값) "
                  "/ 관리부서는 쉼표로 구분", BULK_COLUMNS, []),
        SheetSpec("권한그룹목록", "권한그룹 목록", "현재 설정된 권한그룹",
                  ["권한그룹", "설명"], [[r["name"], r["description"]] for r in roles]),
    ])
    return send_file(buf, mimetype=XLSX_MIME, as_attachment=True, download_name="업무담당자_등록양식.xlsx")


# ================================================================ 사원대장 대조 (퇴사자 계정 정리·부서 갱신)
def _latest_employee_dataset(conn):
    return conn.execute("SELECT * FROM datasets WHERE kind = 'employee' ORDER BY id DESC LIMIT 1").fetchone()


def _sync_plan(conn, ds, name_col, dept_col):
    cols = json.loads(ds["columns_json"])
    rows = cipher().decrypt_obj(ds["data_enc"])
    k_i = cols.index(ds["key_column"])
    n_i = cols.index(name_col) if name_col in cols else None
    d_i = cols.index(dept_col) if dept_col in cols else None
    register = {}
    for r in rows:
        emp_no = norm_text(r[k_i])
        if emp_no and norm_key(emp_no) not in register:
            register[norm_key(emp_no)] = {
                "name": norm_text(r[n_i]) if n_i is not None else "",
                "department": norm_text(r[d_i]) if d_i is not None else "",
            }
    changed, missing = [], []
    for u in conn.execute("SELECT * FROM users WHERE is_active = 1 ORDER BY emp_no"):
        v = register.get(norm_key(u["emp_no"]))
        if v is None:
            if not u["is_admin"]:
                missing.append(u)
            continue
        diff = {}
        if v["name"] and v["name"] != u["name"]:
            diff["name"] = (u["name"], v["name"])
        if d_i is not None and v["department"] and v["department"] != u["department"]:
            diff["department"] = (u["department"], v["department"])
        if diff:
            changed.append({"user": u, "diff": diff})
    return {"changed": changed, "missing": missing, "total": len(register)}


def missing_user_ids(conn):
    """최신 사원대장에 없는 활성 사용자(관리자 제외) — 퇴사·전출 확인 대상."""
    ds = _latest_employee_dataset(conn)
    if ds is None:
        return set()
    return {u["id"] for u in _sync_plan(conn, ds, ds["name_column"], ds["dept_column"])["missing"]}


@bp.route("/users/sync", methods=["GET", "POST"])
def user_sync():
    conn = get_db()
    ds = _latest_employee_dataset(conn)
    if ds is None:
        flash("먼저 사원대장을 업로드하세요.", "error")
        return redirect(url_for("admin.upload", kind="employee"))
    columns = json.loads(ds["columns_json"])
    opts = {
        "name_col": request.values.get("name_col", ds["name_column"] or ""),
        "dept_col": request.values.get("dept_col", ds["dept_column"] or ""),
        "update_existing": request.values.get("update_existing", "1" if request.method == "GET" else ""),
        "deactivate_missing": request.values.get("deactivate_missing", ""),
    }
    plan = _sync_plan(conn, ds, opts["name_col"], opts["dept_col"])

    if request.method == "POST" and request.form.get("confirm") == "1":
        updated = deactivated = 0
        if opts["update_existing"]:
            for c in plan["changed"]:
                u = c["user"]
                conn.execute("UPDATE users SET name = ?, department = ? WHERE id = ?",
                             (c["diff"].get("name", (None, u["name"]))[1],
                              c["diff"].get("department", (None, u["department"]))[1], u["id"]))
                updated += 1
        if opts["deactivate_missing"]:
            for u in plan["missing"]:
                if u["id"] != g.user["id"]:
                    conn.execute("UPDATE users SET is_active = 0, session_nonce = ? WHERE id = ?",
                                 (new_nonce(), u["id"]))
                    deactivated += 1
        audit("USER_SYNC", target=ds["title"], detail=f"정보갱신 {updated} · 비활성화 {deactivated}")
        flash(f"사원대장 대조 완료: 정보 갱신 {updated}명, 비활성화 {deactivated}명", "success")
        return redirect(url_for("admin.users"))

    return render_template("admin/sync.html", ds=ds, columns=columns, opts=opts, plan=plan)


# ================================================================ 권한그룹
@bp.route("/roles", methods=["GET", "POST"])
def roles():
    conn = get_db()
    if request.method == "POST":
        name = request.form.get("name", "").strip()[:50]
        copy_from = request.form.get("copy_from", "")
        if not name:
            flash("권한그룹 이름을 입력하세요.", "error")
        elif conn.execute("SELECT 1 FROM roles WHERE name = ?", (name,)).fetchone():
            flash("같은 이름의 권한그룹이 있습니다.", "error")
        else:
            src = conn.execute("SELECT * FROM roles WHERE id = ?", (copy_from,)).fetchone() if copy_from else None
            fields = {"description": "", "emp_scope": "none", "emp_default": "hide", "pay_scope": "none",
                      "pay_default": "hide", "require_reason": 1, "require_file_pw": 0}
            if src:
                fields = {k: src[k] for k in fields}
            cur = conn.execute(
                "INSERT INTO roles (name, description, emp_scope, emp_default, pay_scope, pay_default,"
                " require_reason, require_file_pw) VALUES (:name, :description, :emp_scope, :emp_default,"
                " :pay_scope, :pay_default, :require_reason, :require_file_pw)", {"name": name, **fields})
            if src:
                conn.execute("INSERT INTO column_perms (role_id, kind, column_name, level)"
                             " SELECT ?, kind, column_name, level FROM column_perms WHERE role_id = ?",
                             (cur.lastrowid, src["id"]))
            audit("ROLE_CREATE", target=name, detail=f"복사 원본: {src['name']}" if src else "")
            return redirect(url_for("admin.role_edit", role_id=cur.lastrowid))
    rows = conn.execute(
        "SELECT r.*, (SELECT COUNT(*) FROM users u WHERE u.role_id = r.id AND u.is_active = 1) AS members"
        " FROM roles r ORDER BY r.id").fetchall()
    return render_template("admin/roles.html", rows=rows)


@bp.route("/roles/<int:role_id>", methods=["GET", "POST"])
def role_edit(role_id):
    conn = get_db()
    role = conn.execute("SELECT * FROM roles WHERE id = ?", (role_id,)).fetchone()
    if role is None:
        abort(404)
    if request.method == "POST":
        f = request.form
        name = f.get("name", "").strip()[:50]
        vals = {k: f.get(k) for k in ("emp_scope", "pay_scope", "emp_default", "pay_default")}
        if not name:
            flash("이름을 입력하세요.", "error")
        elif conn.execute("SELECT 1 FROM roles WHERE name = ? AND id != ?", (name, role_id)).fetchone():
            flash("같은 이름의 권한그룹이 있습니다.", "error")
        elif any(vals[k] not in SCOPES for k in ("emp_scope", "pay_scope")) or \
                any(vals[k] not in LEVELS for k in ("emp_default", "pay_default")):
            flash("설정 값이 올바르지 않습니다.", "error")
        else:
            req_reason = 1 if f.get("require_reason") else 0
            req_pw = 1 if f.get("require_file_pw") else 0
            conn.execute(
                "UPDATE roles SET name = ?, description = ?, emp_scope = ?, emp_default = ?, pay_scope = ?,"
                " pay_default = ?, require_reason = ?, require_file_pw = ? WHERE id = ?",
                (name, f.get("description", "").strip()[:200], vals["emp_scope"], vals["emp_default"],
                 vals["pay_scope"], vals["pay_default"], req_reason, req_pw, role_id))
            summary = []
            for kind, label in KINDS.items():
                count = int(f.get(f"{kind}_count", "0")) if f.get(f"{kind}_count", "").isdigit() else 0
                tally = {"show": 0, "mask": 0, "hide": 0}
                for i in range(count):
                    col, lvl = f.get(f"{kind}_col_{i}"), f.get(f"{kind}_lvl_{i}")
                    if col is None or lvl not in LEVELS:
                        continue
                    conn.execute("INSERT OR REPLACE INTO column_perms (role_id, kind, column_name, level)"
                                 " VALUES (?,?,?,?)", (role_id, kind, col, lvl))
                    tally[lvl] += 1
                scope = vals["emp_scope" if kind == "employee" else "pay_scope"]
                summary.append(f"{label} 범위={SCOPES[scope]}"
                               f" 표시{tally['show']}/마스킹{tally['mask']}/숨김{tally['hide']}")
            summary.append(f"사유필수={'Y' if req_reason else 'N'} 파일암호필수={'Y' if req_pw else 'N'}")
            audit("ROLE_UPDATE", target=name, detail=" · ".join(summary))
            flash("권한그룹을 저장했습니다. 사용자 화면에 바로 반영됩니다.", "success")
            return redirect(url_for("admin.role_edit", role_id=role_id))

    matrices = {}
    for kind in KINDS:
        explicit = {r["column_name"]: r["level"] for r in conn.execute(
            "SELECT column_name, level FROM column_perms WHERE role_id = ? AND kind = ?", (role_id, kind))}
        matrices[kind] = [
            {"name": c, "level": explicit[c] if c in explicit else default_level(role, kind, c),
             "explicit": c in explicit, "tag": column_tag(c)}
            for c in known_columns(conn, kind)
        ]
    members = conn.execute("SELECT COUNT(*) FROM users WHERE role_id = ?", (role_id,)).fetchone()[0]
    return render_template("admin/role_edit.html", role=role, matrices=matrices, members=members)


@bp.route("/roles/<int:role_id>/delete", methods=["POST"])
def role_delete(role_id):
    conn = get_db()
    role = conn.execute("SELECT * FROM roles WHERE id = ?", (role_id,)).fetchone()
    if role is None:
        abort(404)
    if conn.execute("SELECT 1 FROM users WHERE role_id = ? LIMIT 1", (role_id,)).fetchone():
        flash("이 권한그룹에 속한 사용자가 있어 삭제할 수 없습니다. 먼저 사용자의 권한그룹을 바꾸세요.", "error")
        return redirect(url_for("admin.role_edit", role_id=role_id))
    conn.execute("DELETE FROM roles WHERE id = ?", (role_id,))
    audit("ROLE_DELETE", target=role["name"])
    flash(f"'{role['name']}' 권한그룹을 삭제했습니다.", "success")
    return redirect(url_for("admin.roles"))


# ================================================================ 접속기록
def _log_query():
    q = request.args.get("q", "").strip()
    action = request.args.get("action", "")
    d_from = request.args.get("from", "")
    d_to = request.args.get("to", "")
    sql, params = " FROM audit_log WHERE 1=1", []
    if q:
        sql += " AND (emp_no LIKE ? OR user_name LIKE ? OR target LIKE ? OR ip LIKE ?)"
        params += [f"%{q}%"] * 4
    if action in ACTIONS:
        sql += " AND action = ?"
        params.append(action)
    if _DATE_RE.match(d_from):
        sql += " AND ts >= ?"
        params.append(d_from)
    if _DATE_RE.match(d_to):
        sql += " AND ts < ?"
        params.append(d_to + " 99")  # 해당 일자 끝까지 포함
    return sql, params, {"q": q, "action": action, "from": d_from, "to": d_to}


@bp.route("/logs")
def logs():
    conn = get_db()
    sql, params, filters = _log_query()
    page = max(int(request.args.get("page", "1")) if request.args.get("page", "1").isdigit() else 1, 1)
    per = 50
    total = conn.execute("SELECT COUNT(*)" + sql, params).fetchone()[0]
    rows = conn.execute("SELECT *" + sql + " ORDER BY id DESC LIMIT ? OFFSET ?",
                        params + [per, (page - 1) * per]).fetchall()
    pages = max((total + per - 1) // per, 1)
    return render_template("admin/logs.html", rows=rows, total=total, page=page, pages=pages, filters=filters)


@bp.route("/logs/export")
def logs_export():
    conn = get_db()
    sql, params, filters = _log_query()
    rows = conn.execute("SELECT *" + sql + " ORDER BY id DESC LIMIT 200000", params).fetchall()
    stamp = datetime.now()
    columns = ["일시", "사번", "이름", "접속IP", "행위", "대상", "상세"]
    data = [[r["ts"], r["emp_no"], r["user_name"], r["ip"], ACTIONS.get(r["action"], r["action"]), r["target"],
             r["detail"]] for r in rows]
    if not data:
        flash("내보낼 기록이 없습니다.", "info")
        return redirect(url_for("admin.logs", **filters))
    desc = ", ".join(f"{k}={v}" for k, v in filters.items() if v) or "전체"
    buf = build_xlsx("개인정보처리시스템 접속기록", f"조건: {desc} · 추출: {g.user['name']}({g.user['emp_no']}) "
                     f"{stamp:%Y-%m-%d %H:%M}", columns, data)
    audit("LOG_EXPORT", detail=f"{len(data)}건 · {desc}")
    return send_file(buf, mimetype=XLSX_MIME, as_attachment=True,
                     download_name=f"접속기록_{stamp:%Y%m%d_%H%M}.xlsx")
