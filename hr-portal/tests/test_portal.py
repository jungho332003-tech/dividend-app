import io
import os
import re
import subprocess
import sys

import openpyxl
import pytest
from werkzeug.security import generate_password_hash

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from hrportal import create_app  # noqa: E402
from hrportal.access import mask_value  # noqa: E402
from hrportal.db import create_user, get_db  # noqa: E402
from hrportal.excel_io import ParseError, parse_upload  # noqa: E402

SAMPLE = os.path.join(ROOT, "sample")
ADMIN_PW = "Admin!2345"
TOKEN = "test-csrf-token"


@pytest.fixture(scope="session", autouse=True)
def samples():
    subprocess.run([sys.executable, os.path.join(ROOT, "tools", "make_sample.py")], check=True,
                   capture_output=True)


@pytest.fixture
def app(tmp_path):
    app = create_app({"INSTANCE_PATH": str(tmp_path / "instance"), "TESTING": True})
    with app.app_context():
        conn = get_db()
        role = conn.execute("SELECT id FROM roles WHERE name = '인사관리자'").fetchone()
        create_user(conn, "9001", "관리자", generate_password_hash(ADMIN_PW), department="인사팀",
                    role_id=role["id"], is_admin=True, must_change_pw=False)
        conn.commit()
    return app


def client_for(app):
    c = app.test_client()
    with c.session_transaction() as s:
        s["_csrf"] = TOKEN
    return c


def post(c, url, data=None, **kw):
    data = dict(data or {})
    data["_csrf"] = TOKEN
    return c.post(url, data=data, **kw)


def login(app, emp_no, pw):
    c = client_for(app)
    r = post(c, "/login", {"emp_no": emp_no, "password": pw})
    assert r.status_code == 302, r.data.decode()[:500]
    with c.session_transaction() as s:
        s["_csrf"] = TOKEN
    return c


def upload(c, path, kind, **extra):
    with open(path, "rb") as f:
        data = {"kind": kind, "file": (io.BytesIO(f.read()), os.path.basename(path)), "publish": "now"}
    data.update(extra)
    r = post(c, "/admin/upload", data, content_type="multipart/form-data")
    assert r.status_code == 302, r.data.decode()
    return int(r.headers["Location"].rstrip("/").split("/")[-1])


def sync_accounts(c):
    r = post(c, "/admin/users/sync", {"confirm": "1", "name_col": "성명", "dept_col": "부서", "role_id": "1",
                                       "update_existing": "1"})
    html = r.data.decode()
    return dict(re.findall(r"<tr><td>(\d+)</td><td>[^<]*</td><td>[^<]*</td><td class=\"mono\">([^<]+)</td></tr>", html))


def set_role_columns(app, role_name, kind, levels):
    with app.app_context():
        conn = get_db()
        rid = conn.execute("SELECT id FROM roles WHERE name = ?", (role_name,)).fetchone()["id"]
        for col, lvl in levels.items():
            conn.execute("INSERT OR REPLACE INTO column_perms VALUES (?,?,?,?)", (rid, kind, col, lvl))
        conn.commit()
        return rid


def first_login(app, emp_no, temp):
    c = login(app, emp_no, temp)
    assert c.get("/").headers["Location"].endswith("/password")
    new = "Newpass!234"
    r = post(c, "/password", {"current": temp, "new": new, "confirm": new})
    assert r.status_code == 302 and r.headers["Location"].endswith("/")
    return c


def read_xlsx(resp):
    wb = openpyxl.load_workbook(io.BytesIO(resp.data))
    return [[c for c in row] for row in wb.active.iter_rows(values_only=True)]


@pytest.fixture
def world(app):
    """관리자가 사원대장·급여대장을 올리고 계정을 동기화한 상태."""
    admin = login(app, "9001", ADMIN_PW)
    emp_id = upload(admin, os.path.join(SAMPLE, "사원대장_샘플.xlsx"), "employee")
    pay_id = upload(admin, os.path.join(SAMPLE, "급여대장_2026-11_샘플.xlsx"), "payroll", period="2026-11",
                    pay_date="2026-11-25")
    temps = sync_accounts(admin)
    set_role_columns(app, "일반직원", "employee",
                     {"사번": "show", "성명": "show", "부서": "show", "직급": "show", "내선번호": "show",
                      "휴대폰": "mask", "주민등록번호": "hide"})
    set_role_columns(app, "일반직원", "payroll", {"인사메모": "hide"})
    return {"admin": admin, "emp_id": emp_id, "pay_id": pay_id, "temps": temps}


# ---------------------------------------------------------------- 최초 설정
def test_setup_only_from_localhost(tmp_path):
    app = create_app({"INSTANCE_PATH": str(tmp_path / "i2"), "TESTING": True})
    c = client_for(app)
    assert c.get("/login").headers["Location"].endswith("/setup")
    remote = c.get("/setup", environ_base={"REMOTE_ADDR": "10.1.2.3"})
    assert "서버 PC에서만" in remote.data.decode()
    r = post(c, "/setup", {"emp_no": "A1", "name": "홍길동", "password": "Strong!Pass1", "confirm": "Strong!Pass1"})
    assert r.status_code == 302 and "/admin" in r.headers["Location"]
    assert c.get("/setup").status_code == 404  # 이후에는 사용 불가


# ---------------------------------------------------------------- 핵심 흐름
def test_sync_creates_accounts_with_temp_passwords(world):
    assert set(world["temps"]) == {str(n) for n in range(1001, 1011)}
    assert all(len(p) == 12 for p in world["temps"].values())


def test_employee_sees_only_own_payroll(app, world):
    c = first_login(app, "1004", world["temps"]["1004"])
    home = c.get("/").data.decode()
    assert "2026년 11월 급여대장" in home and "사원대장" in home

    view = c.get(f"/d/{world['pay_id']}").data.decode()
    assert "최매출" in view and "김인사" not in view
    assert "연장근로시간" in view and "인사메모" not in view  # 숨김 컬럼

    rows = read_xlsx(c.get(f"/d/{world['pay_id']}/download"))
    flat = [str(v) for r in rows for v in r if v is not None]
    assert "최매출" in flat and "김인사" not in flat and "인사메모" not in flat
    assert any("다운로드: 최매출(1004)" in v for v in flat)  # 다운로드자 표시


def test_employee_register_column_permissions(app, world):
    c = first_login(app, "1005", world["temps"]["1005"])
    rows = read_xlsx(c.get(f"/d/{world['emp_id']}/download"))
    header = rows[3]
    assert list(header) == ["사번", "성명", "부서", "직급", "휴대폰", "내선번호"]  # 원본 순서 유지, 나머지 숨김
    body = rows[4:]
    assert len(body) == 10
    assert all(re.fullmatch(r"010-\*\*\*\*-\d{4}", r[4]) for r in body)
    text = " ".join(str(v) for r in rows for v in r if v is not None)
    assert "주민" not in text and "110-3" not in text and "sample.co.kr" not in text


def test_dept_scope_with_new_role(app, world):
    rid = set_role_columns(app, "일반직원", "payroll", {})
    admin = world["admin"]
    r = post(admin, "/admin/roles", {"name": "부서장", "copy_from": str(rid)})
    new_rid = int(r.headers["Location"].split("/")[-1])
    post(admin, f"/admin/roles/{new_rid}", {"name": "부서장", "emp_scope": "all", "emp_default": "hide",
                                           "pay_scope": "dept", "pay_default": "show"})
    with app.app_context():
        conn = get_db()
        uid = conn.execute("SELECT id FROM users WHERE emp_no = '1003'").fetchone()["id"]
        conn.execute("UPDATE users SET role_id = ? WHERE id = ?", (new_rid, uid))
        conn.commit()
    c = first_login(app, "1003", world["temps"]["1003"])
    view = c.get(f"/d/{world['pay_id']}").data.decode()
    for name in ("박영업", "최매출", "정고객"):
        assert name in view
    for name in ("김인사", "강개발", "임회계"):
        assert name not in view


def test_publish_hold_and_schedule(app, world):
    admin = world["admin"]
    hold_id = upload(admin, os.path.join(SAMPLE, "급여대장_2026-10_샘플.xlsx"), "payroll", period="2026-10",
                     publish="hold")
    later_id = upload(admin, os.path.join(SAMPLE, "급여대장_2026-10_샘플.xlsx"), "payroll", period="2026-10",
                      title="2026년 10월 상여", publish="later", publish_at="2099-01-01T09:00")
    c = first_login(app, "1002", world["temps"]["1002"])
    home = c.get("/").data.decode()
    assert "10월" not in home
    assert c.get(f"/d/{hold_id}").status_code == 404
    assert c.get(f"/d/{later_id}/download").status_code == 404
    post(admin, f"/admin/datasets/{hold_id}/publish", {"action": "now"})
    assert c.get(f"/d/{hold_id}").status_code == 200


def test_old_employee_register_not_served(app, world):
    newer = upload(world["admin"], os.path.join(SAMPLE, "사원대장_샘플.xlsx"), "employee")
    c = first_login(app, "1002", world["temps"]["1002"])
    assert c.get(f"/d/{world['emp_id']}").status_code == 404
    assert c.get(f"/d/{newer}").status_code == 200


# ---------------------------------------------------------------- 보안
def test_login_lockout(app, world):
    c = client_for(app)
    for _ in range(5):
        post(c, "/login", {"emp_no": "1006", "password": "wrong"})
    r = post(c, "/login", {"emp_no": "1006", "password": world["temps"]["1006"]})
    assert r.status_code == 200 and "잠겼습니다" in r.data.decode()


def test_csrf_required(app):
    c = app.test_client()
    assert c.post("/login", data={"emp_no": "9001", "password": ADMIN_PW}).status_code == 400


def test_employee_cannot_open_admin(app, world):
    c = first_login(app, "1007", world["temps"]["1007"])
    assert c.get("/admin/").status_code == 403
    assert c.get(f"/admin/datasets/{world['pay_id']}/download").status_code == 403


def test_deactivated_user_session_is_killed(app, world):
    c = first_login(app, "1008", world["temps"]["1008"])
    assert c.get("/").status_code == 200
    with app.app_context():
        uid = get_db().execute("SELECT id FROM users WHERE emp_no = '1008'").fetchone()["id"]
    post(world["admin"], f"/admin/users/{uid}", {"name": "장서버", "department": "개발팀", "role_id": "1"})
    assert c.get("/").status_code == 302  # 비활성화 → 로그인 화면으로


def test_data_encrypted_at_rest(app, world):
    blob = b""
    for suffix in ("", "-wal"):
        p = app.config["DATABASE"] + suffix
        if os.path.exists(p):
            blob += open(p, "rb").read()
    assert "800315-1107919".encode() not in blob
    assert "4800000".encode() not in blob


def test_audit_log_records_downloads(app, world):
    c = first_login(app, "1009", world["temps"]["1009"])
    c.get(f"/d/{world['pay_id']}/download")
    with app.app_context():
        row = get_db().execute("SELECT * FROM audit_log WHERE action = 'DOWNLOAD' ORDER BY id DESC").fetchone()
    assert row["emp_no"] == "1009" and "1명" in row["detail"]
    r = world["admin"].get("/admin/logs/export")
    assert r.status_code == 200 and r.mimetype.endswith("sheet")


# ---------------------------------------------------------------- 단위
def test_mask_value():
    assert mask_value("900101-1234567", "주민등록번호") == "900101-1******"
    assert mask_value("01012345678", "휴대폰") == "010-****-5678"
    assert mask_value("홍길동", "성명") == "홍*동"
    assert mask_value(3500000, "기본급") == "***"
    assert mask_value("110-123-456789", "급여계좌") == "***-***-**6789"
    assert mask_value("1990-01-02", "생년월일") == "1990-**-**"


def test_parse_csv_cp949_and_html_disguised_xls():
    csv_bytes = "제목줄\n사원번호,이름,소속,기본급\n0012,홍길동,영업팀,\"3,500,000\"\n".encode("cp949")
    t = parse_upload(csv_bytes, "a.csv")
    assert t.key_column == "사원번호" and t.dept_column == "소속" and t.header_row == 2
    assert t.rows == [["0012", "홍길동", "영업팀", 3500000]]
    with pytest.raises(ParseError, match="HTML"):
        parse_upload(b"<html><table><tr><td>x</td></tr></table></html>", "export.xls")


def test_parse_reports_missing_key_column():
    wb = openpyxl.Workbook()
    wb.active.append(["이름", "부서"])
    wb.active.append(["홍길동", "영업"])
    buf = io.BytesIO()
    wb.save(buf)
    with pytest.raises(ParseError, match="사번"):
        parse_upload(buf.getvalue(), "x.xlsx")


def test_exported_excel_never_contains_formulas(app):
    from hrportal.excel_io import build_xlsx
    buf = build_xlsx("t", "s", ["사번", "메모"], [["=1+1", "=HYPERLINK(\"http://x\")"], ["2", "ok"]])
    ws = openpyxl.load_workbook(buf).active
    assert ws["A5"].value == "=1+1" and ws["A5"].data_type == "s"
    assert ws["B5"].data_type == "s"


def test_failed_login_name_is_safe_in_log_export(app):
    c = client_for(app)
    post(c, "/login", {"emp_no": "=cmd|' /C calc'!A0", "password": "x"})
    admin = login(app, "9001", ADMIN_PW)
    ws = openpyxl.load_workbook(io.BytesIO(admin.get("/admin/logs/export").data)).active
    cells = [c for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")]
    assert cells and all(c.data_type == "s" for c in cells)
