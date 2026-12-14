"""직원 화면: 내게 허용된 대장 목록 → 화면 조회 / 엑셀 다운로드."""
import re
from datetime import datetime

from flask import Blueprint, abort, flash, g, redirect, render_template, send_file, url_for

from .access import KINDS, project, role_scope
from .db import get_db, now_minute
from .excel_io import build_xlsx
from .security import audit, cipher, login_required

bp = Blueprint("portal", __name__)

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_VISIBLE = "published = 1 AND (publish_at IS NULL OR publish_at = '' OR publish_at <= ?)"
_LIST_COLS = "id, kind, period, title, pay_date, notice, row_count, uploaded_at, publish_at"


def current_employee_dataset(conn):
    return conn.execute(
        f"SELECT {_LIST_COLS} FROM datasets WHERE kind = 'employee' AND {_VISIBLE} ORDER BY id DESC LIMIT 1",
        (now_minute(),),
    ).fetchone()


def visible_payrolls(conn):
    return conn.execute(
        f"SELECT {_LIST_COLS} FROM datasets WHERE kind = 'payroll' AND {_VISIBLE} ORDER BY period DESC, id DESC",
        (now_minute(),),
    ).fetchall()


def _accessible_dataset(ds_id):
    conn = get_db()
    ds = conn.execute("SELECT * FROM datasets WHERE id = ?", (ds_id,)).fetchone()
    if ds is None or role_scope(g.role, ds["kind"]) == "none":
        abort(404)
    if ds["kind"] == "employee":
        cur = current_employee_dataset(conn)
        if cur is None or cur["id"] != ds["id"]:  # 직원에게는 최신 사원대장만 제공
            abort(404)
    elif not any(p["id"] == ds["id"] for p in visible_payrolls(conn)):
        abort(404)
    return ds


def _projected(ds):
    rows = cipher().decrypt_obj(ds["data_enc"])
    return project(get_db(), g.user, g.role, ds, rows)


@bp.route("/")
@login_required
def home():
    conn = get_db()
    emp_ds = current_employee_dataset(conn) if role_scope(g.role, "employee") != "none" else None
    payrolls = visible_payrolls(conn) if role_scope(g.role, "payroll") != "none" else []
    return render_template("home.html", emp_ds=emp_ds, payrolls=payrolls)


@bp.route("/d/<int:ds_id>")
@login_required
def view(ds_id):
    ds = _accessible_dataset(ds_id)
    columns, rows = _projected(ds)
    audit("VIEW", target=ds["title"], detail=f"{len(rows)}명 · {len(columns)}개 항목")
    scope = role_scope(g.role, ds["kind"])
    return render_template("view.html", ds=ds, columns=columns, rows=rows, scope=scope,
                           kind_label=KINDS[ds["kind"]])


@bp.route("/d/<int:ds_id>/download")
@login_required
def download(ds_id):
    ds = _accessible_dataset(ds_id)
    columns, rows = _projected(ds)
    if not rows or not columns:
        flash("다운로드할 수 있는 자료가 없습니다.", "error")
        return redirect(url_for("portal.view", ds_id=ds_id))
    stamp = datetime.now()
    who = f"{g.user['name']}({g.user['emp_no']})"
    subtitle = f"다운로드: {who} · {stamp:%Y-%m-%d %H:%M} · 대외비 — 무단 복제·배포 금지"
    if ds["pay_date"]:
        subtitle = f"지급일: {ds['pay_date']} · " + subtitle
    buf = build_xlsx(ds["title"], subtitle, columns, rows, footer=f"{who} 다운로드 {stamp:%Y-%m-%d %H:%M}")
    audit("DOWNLOAD", target=ds["title"], detail=f"{len(rows)}명 · {len(columns)}개 항목 · 엑셀")
    filename = safe_filename(f"{ds['title']}_{g.user['emp_no']}_{stamp:%Y%m%d}.xlsx")
    return send_file(buf, mimetype=XLSX_MIME, as_attachment=True, download_name=filename)


def safe_filename(name):
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", name).strip(" .")
    return name or "download.xlsx"
