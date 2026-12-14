"""업무 담당자 화면: 권한에 맞는 대장 조회 / 사유 확인 후 엑셀 다운로드."""
import re
from datetime import datetime

from flask import Blueprint, abort, flash, g, redirect, render_template, request, send_file, url_for

from .access import KINDS, project, role_scope
from .db import get_db, now_minute
from .excel_io import SheetSpec, build_workbook, combine_tables
from .security import audit, cipher, login_required

bp = Blueprint("portal", __name__)

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_VISIBLE = "published = 1 AND (publish_at IS NULL OR publish_at = '' OR publish_at <= ?)"
_LIST_COLS = "id, kind, period, title, pay_date, notice, row_count, uploaded_at, publish_at"
MAX_MULTI = 24  # 한 번에 받을 수 있는 대장 수(예: 2년치 급여대장)
MIN_FILE_PW = 6

# 다운로드 사유 입력칸의 추천 목록 (직접 입력도 가능)
PURPOSES = [
    "급여 정산·지급",
    "인건비 결산·회계 처리",
    "4대보험·원천세 신고",
    "연말정산",
    "퇴직금·평균임금 산정",
    "인사 발령·평가 자료",
    "감사·외부기관 제출",
]


def current_employee_dataset(conn):
    """공개된 사원대장 중 최신."""
    return conn.execute(
        f"SELECT {_LIST_COLS} FROM datasets WHERE kind = 'employee' AND {_VISIBLE} ORDER BY id DESC LIMIT 1",
        (now_minute(),),
    ).fetchone()


def visible_datasets(conn, kind):
    order = "period DESC, id DESC" if kind == "payroll" else "id DESC"
    return conn.execute(
        f"SELECT {_LIST_COLS} FROM datasets WHERE kind = ? AND {_VISIBLE} ORDER BY {order}",
        (kind, now_minute()),
    ).fetchall()


def _accessible_dataset(ds_id):
    conn = get_db()
    ds = conn.execute("SELECT * FROM datasets WHERE id = ?", (ds_id,)).fetchone()
    if ds is None or role_scope(g.role, ds["kind"]) == "none":
        abort(404)
    if not any(v["id"] == ds["id"] for v in visible_datasets(conn, ds["kind"])):
        abort(404)
    return ds


def _projected(ds):
    rows = cipher().decrypt_obj(ds["data_enc"])
    return project(get_db(), g.user, g.role, ds, rows)


@bp.route("/")
@login_required
def home():
    conn = get_db()
    emp_list = visible_datasets(conn, "employee") if role_scope(g.role, "employee") != "none" else []
    payrolls = visible_datasets(conn, "payroll") if role_scope(g.role, "payroll") != "none" else []
    return render_template("home.html", emp_list=emp_list, payrolls=payrolls,
                           latest_emp_id=emp_list[0]["id"] if emp_list else None, max_multi=MAX_MULTI)


@bp.route("/d/<int:ds_id>")
@login_required
def view(ds_id):
    ds = _accessible_dataset(ds_id)
    columns, rows = _projected(ds)
    audit("VIEW", target=ds["title"], detail=f"{len(rows)}명 · {len(columns)}개 항목")
    return render_template("view.html", ds=ds, columns=columns, rows=rows, scope=role_scope(g.role, ds["kind"]),
                           kind_label=KINDS[ds["kind"]])


@bp.route("/d/<int:ds_id>/download")
@login_required
def download_one(ds_id):
    return redirect(url_for("portal.download", ids=ds_id))


def _requested_ids(values):
    ids = []
    for raw in values.getlist("ids"):
        for part in str(raw).split(","):
            if part.strip().isdigit() and int(part) not in ids:
                ids.append(int(part))
    if not ids:
        abort(404)
    if len(ids) > MAX_MULTI:
        abort(400, f"한 번에 최대 {MAX_MULTI}개까지 받을 수 있습니다.")
    return ids


@bp.route("/download", methods=["GET", "POST"])
@login_required
def download():
    ids = _requested_ids(request.values)
    datasets = [_accessible_dataset(i) for i in ids]
    projected = [(ds, *_projected(ds)) for ds in datasets]
    payroll_n = sum(1 for ds in datasets if ds["kind"] == "payroll")
    need_reason = bool(g.role["require_reason"])
    need_pw = bool(g.role["require_file_pw"])
    form = {"reason": "", "combine": "1"}

    if request.method == "POST":
        form = {"reason": request.form.get("reason", "").strip()[:200], "combine": request.form.get("combine", "")}
        pw, pw2 = request.form.get("file_pw", ""), request.form.get("file_pw2", "")
        errors = []
        if need_reason and len(form["reason"]) < 2:
            errors.append("다운로드 사유를 입력하세요.")
        if need_pw and not pw:
            errors.append("이 권한그룹은 엑셀 열기 암호를 반드시 설정해야 합니다.")
        if pw and len(pw) < MIN_FILE_PW:
            errors.append(f"엑셀 열기 암호는 {MIN_FILE_PW}자 이상으로 입력하세요.")
        if pw != pw2:
            errors.append("엑셀 열기 암호와 확인 값이 다릅니다.")
        if not any(rows and cols for _, cols, rows in projected):
            errors.append("다운로드할 수 있는 자료가 없습니다.")
        if not errors:
            return _send(projected, form, pw or None)
        for e in errors:
            flash(e, "error")

    items = [{"ds": ds, "rows": len(rows), "cols": len(cols)} for ds, cols, rows in projected]
    return render_template("download.html", items=items, ids=ids, need_reason=need_reason, need_pw=need_pw,
                           purposes=PURPOSES, form=form, payroll_n=payroll_n, min_pw=MIN_FILE_PW)


def _send(projected, form, password):
    stamp = datetime.now()
    who = f"{g.user['name']}({g.user['emp_no']})"
    reason = form["reason"]
    base = f"다운로드: {who} · {stamp:%Y-%m-%d %H:%M}" + (f" · 사유: {reason}" if reason else "") + " · 대외비"

    sheets = []
    usable = [(ds, cols, rows) for ds, cols, rows in projected if cols]
    payrolls = [(ds, cols, rows) for ds, cols, rows in usable if ds["kind"] == "payroll"]
    if form["combine"] and len(payrolls) >= 2:
        # 여러 달을 한 표로: 첫 열에 귀속월
        ordered = sorted(payrolls, key=lambda t: (t[0]["period"], t[0]["id"]))
        per_month = {}
        for ds, _, _ in ordered:
            per_month[ds["period"]] = per_month.get(ds["period"], 0) + 1

        def label(ds):  # 같은 달에 급여·상여 등 여러 대장이 있으면 제목까지 표시
            return ds["period"] if per_month[ds["period"]] == 1 else f"{ds['period']} {ds['title']}"

        cols, rows = combine_tables([(label(ds), c, r) for ds, c, r in ordered])
        title = f"급여대장 통합 ({ordered[0][0]['period']} ~ {ordered[-1][0]['period']})"
        sheets.append(SheetSpec("통합", title, base, cols, rows))
    for ds, cols, rows in sorted(usable, key=lambda t: (t[0]["kind"], t[0]["period"], t[0]["id"])):
        sub = (f"지급일: {ds['pay_date']} · " if ds["pay_date"] else "") + base
        name = ds["period"] if ds["kind"] == "payroll" else "사원대장 " + ds["period"]
        sheets.append(SheetSpec(name, ds["title"], sub, cols, rows))

    buf = build_workbook(sheets, footer=f"{who} 다운로드 {stamp:%Y-%m-%d %H:%M}", password=password)
    for ds, cols, rows in projected:
        audit("DOWNLOAD", target=ds["title"], commit=False,
              detail=f"{len(rows)}명 · {len(cols)}개 항목 · 사유: {reason or '-'}"
                     f"{' · 열기암호 설정' if password else ''}{f' · {len(projected)}개 묶음' if len(projected) > 1 else ''}")
    get_db().commit()

    if len(projected) == 1:
        name = f"{projected[0][0]['title']}_{g.user['emp_no']}_{stamp:%Y%m%d}.xlsx"
    else:
        periods = sorted(ds["period"] for ds, _, _ in projected)
        name = f"{KINDS[projected[0][0]['kind']]}_{periods[0]}~{periods[-1]}_{g.user['emp_no']}_{stamp:%Y%m%d}.xlsx"
    return send_file(buf, mimetype=XLSX_MIME, as_attachment=True, download_name=safe_filename(name))


def safe_filename(name):
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", name).strip(" .")
    return name or "download.xlsx"
