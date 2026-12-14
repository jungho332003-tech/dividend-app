import io
import os
import re
import sqlite3
import subprocess
import sys

import msoffcrypto
import openpyxl
import pytest
from werkzeug.security import generate_password_hash

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from hrportal import create_app  # noqa: E402
from hrportal.access import mask_value  # noqa: E402
from hrportal.db import create_user, get_db  # noqa: E402
from hrportal.excel_io import ParseError, build_xlsx, parse_upload  # noqa: E402

SAMPLE = os.path.join(ROOT, "sample")
ADMIN_PW = "Admin!2345"
NEW_PW = "Newpass!234"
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


def xlsx_bytes(header, rows, title_rows=0):
    wb = openpyxl.Workbook()
    for _ in range(title_rows):
        wb.active.append(["제목"])
    wb.active.append(header)
    for r in rows:
        wb.active.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def upload(c, path, kind, **extra):
    with open(path, "rb") as f:
        data = {"kind": kind, "file": (io.BytesIO(f.read()), os.path.basename(path)), "publish": "now"}
    data.update(extra)
    r = post(c, "/admin/upload", data, content_type="multipart/form-data")
    assert r.status_code == 302, r.data.decode()
    return int(r.headers["Location"].rstrip("/").split("/")[-1])


def bulk_register(c, rows, **form):
    data = {"file": (io.BytesIO(xlsx_bytes(["사번", "성명", "부서", "권한그룹", "관리부서"], rows, 1)), "명단.xlsx")}
    data.update(form)
    r = post(c, "/admin/users/bulk", data, content_type="multipart/form-data")
    html = r.data.decode()
    issued = dict(re.findall(r'<tr><td>([^<]+)</td><td>[^<]*</td><td>[^<]*</td><td>[^<]*</td>'
                             r'<td class="mono">([^<]+)</td></tr>', html))
    return issued, html


def first_login(app, emp_no, temp):
    c = login(app, emp_no, temp)
    assert c.get("/").headers["Location"].endswith("/password")
    r = post(c, "/password", {"current": temp, "new": NEW_PW, "confirm": NEW_PW})
    assert r.status_code == 302 and r.headers["Location"].endswith("/")
    return c


def set_role_columns(app, role_name, kind, levels):
    with app.app_context():
        conn = get_db()
        rid = conn.execute("SELECT id FROM roles WHERE name = ?", (role_name,)).fetchone()["id"]
        for col, lvl in levels.items():
            conn.execute("INSERT OR REPLACE INTO column_perms VALUES (?,?,?,?)", (rid, kind, col, lvl))
        conn.commit()
        return rid


def sheets_of(data, password=None):
    buf = io.BytesIO(data)
    if password:
        f = msoffcrypto.OfficeFile(buf)
        f.load_key(password=password)
        out = io.BytesIO()
        f.decrypt(out)
        buf = out
    wb = openpyxl.load_workbook(buf)
    return {ws.title: [list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets}


def flat(rows):
    return [str(v) for r in rows for v in r if v is not None]


@pytest.fixture
def world(app):
    """인사팀이 대장을 올리고 업무 담당자(회계·재무, 부서장)를 등록한 상태."""
    admin = login(app, "9001", ADMIN_PW)
    emp_id = upload(admin, os.path.join(SAMPLE, "사원대장_샘플.xlsx"), "employee")
    pay10 = upload(admin, os.path.join(SAMPLE, "급여대장_2026-10_샘플.xlsx"), "payroll", period="2026-10")
    pay11 = upload(admin, os.path.join(SAMPLE, "급여대장_2026-11_샘플.xlsx"), "payroll", period="2026-11",
                   pay_date="2026-11-25")
    issued, _ = bulk_register(admin, [["1009", "임회계", "재무팀", "회계·재무", None],
                                      ["1003", "박영업", "영업1팀", "부서장", None]])
    set_role_columns(app, "회계·재무", "payroll", {"인사메모": "hide"})
    set_role_columns(app, "부서장", "employee", {"사번": "show", "성명": "show", "부서": "show", "직급": "show",
                                              "휴대폰": "mask"})
    return {"admin": admin, "emp_id": emp_id, "pay10": pay10, "pay11": pay11, "temps": issued}


# ---------------------------------------------------------------- 최초 설정
def test_setup_only_from_localhost(tmp_path):
    app = create_app({"INSTANCE_PATH": str(tmp_path / "i2"), "TESTING": True})
    c = client_for(app)
    assert c.get("/login").headers["Location"].endswith("/setup")
    remote = c.get("/setup", environ_base={"REMOTE_ADDR": "10.1.2.3"})
    assert "서버 PC에서만" in remote.data.decode()
    r = post(c, "/setup", {"emp_no": "A1", "name": "홍길동", "password": "Strong!Pass1", "confirm": "Strong!Pass1"})
    assert r.status_code == 302 and "/admin" in r.headers["Location"]
    assert c.get("/setup").status_code == 404


def test_default_roles_are_business_roles(app):
    with app.app_context():
        names = [r["name"] for r in get_db().execute("SELECT name FROM roles ORDER BY id")]
    assert names == ["인사관리자", "회계·재무", "부서장"]


# ---------------------------------------------------------------- 계정
def test_bulk_registration(app, world):
    assert set(world["temps"]) == {"1009", "1003"}
    issued, html = bulk_register(world["admin"], [["1009", "임회계", "재무팀", "회계·재무", None],
                                                  ["2001", "신입", "총무팀", "없는그룹", None],
                                                  ["2002", "", "총무팀", "", None]])
    assert issued == {}
    assert "이미 등록된 사번" in html and "없는 권한그룹" in html and "성명 없음" in html
    with app.app_context():
        assert get_db().execute("SELECT COUNT(*) FROM users").fetchone()[0] == 3  # 관리자 + 2명만
    r = world["admin"].get("/admin/users/bulk/template")
    assert r.status_code == 200 and "권한그룹목록" in sheets_of(r.data)


def test_register_reconcile_flags_and_deactivates_leavers(app, world):
    admin = world["admin"]
    issued, _ = bulk_register(admin, [["3001", "퇴사자", "영업2팀", "부서장", None]])
    assert "3001" in issued
    assert "사원대장에 없는 계정" in admin.get("/admin/").data.decode()
    page = admin.get("/admin/users?status=missing").data.decode()
    assert "퇴사자" in page and "임회계" not in page
    post(admin, "/admin/users/sync", {"confirm": "1", "name_col": "성명", "dept_col": "부서",
                                       "deactivate_missing": "1"})
    with app.app_context():
        row = get_db().execute("SELECT is_active FROM users WHERE emp_no = '3001'").fetchone()
    assert row["is_active"] == 0


# ---------------------------------------------------------------- 조회·다운로드
def test_finance_download_requires_reason_and_password(app, world):
    c = first_login(app, "1009", world["temps"]["1009"])
    url = f"/download?ids={world['pay11']}"
    assert "다운로드 사유" in c.get(url).data.decode()

    r = post(c, "/download", {"ids": world["pay11"]})
    assert r.mimetype == "text/html" and "사유를 입력" in r.data.decode()
    r = post(c, "/download", {"ids": world["pay11"], "reason": "11월 인건비 결산"})
    assert r.mimetype == "text/html" and "열기 암호" in r.data.decode()

    r = post(c, "/download", {"ids": world["pay11"], "reason": "11월 인건비 결산",
                              "file_pw": "Secret#1", "file_pw2": "Secret#1"})
    assert r.mimetype.endswith("sheet") and r.data[:4] == b"\xd0\xcf\x11\xe0"  # 암호화된 엑셀
    with pytest.raises(Exception):
        openpyxl.load_workbook(io.BytesIO(r.data))
    rows = list(sheets_of(r.data, "Secret#1").values())[0]
    text = flat(rows)
    assert "김인사" in text and "최매출" in text and "인사메모" not in text  # 전체 행, 숨김 컬럼 제외
    assert any("사유: 11월 인건비 결산" in v for v in text)
    with app.app_context():
        log = get_db().execute("SELECT detail FROM audit_log WHERE action='DOWNLOAD' ORDER BY id DESC").fetchone()
    assert "11월 인건비 결산" in log["detail"] and "열기암호" in log["detail"]


def test_multi_month_download_with_combined_sheet(app, world):
    c = login(app, "9001", ADMIN_PW)  # 인사관리자: 사유·암호 필수 아님
    r = post(c, "/download", {"ids": [world["pay10"], world["pay11"]], "combine": "1"})
    sheets = sheets_of(r.data)
    assert list(sheets) == ["통합", "2026-10", "2026-11"]
    combined = sheets["통합"]
    assert combined[3][0] == "귀속월" and combined[3][1] == "사번"
    months = [row[0] for row in combined[4:]]
    assert months.count("2026-10") == 11 and months.count("2026-11") == 11
    assert "2026-10~2026-11" in r.headers["Content-Disposition"]


def test_department_head_sees_own_department_only(app, world):
    c = first_login(app, "1003", world["temps"]["1003"])
    view = c.get(f"/d/{world['emp_id']}").data.decode()
    for name in ("박영업", "최매출", "정고객"):
        assert name in view
    for name in ("김인사", "강개발", "임회계"):
        assert name not in view
    assert "010-****-" in view and "주민" not in view and "sample.co.kr" not in view
    assert c.get(f"/d/{world['pay11']}").status_code == 404  # 급여대장 접근 불가
    assert "급여대장" not in c.get("/").data.decode()


def test_sensitive_columns_masked_until_explicitly_shown(app, world):
    c = login(app, "9001", ADMIN_PW)  # 인사관리자 기본값 '표시'
    view = c.get(f"/d/{world['emp_id']}").data.decode()
    assert "800315-1******" in view and "800315-1107919" not in view  # 주민번호: 기본 마스킹
    assert "user1001@sample.co.kr" in view  # 개인정보(이메일)는 기본값대로 표시
    set_role_columns(app, "인사관리자", "employee", {"주민등록번호": "show"})
    assert "800315-1107919" in c.get(f"/d/{world['emp_id']}").data.decode()


def test_past_employee_registers_and_publish_controls(app, world):
    admin = world["admin"]
    newer = upload(admin, os.path.join(SAMPLE, "사원대장_샘플.xlsx"), "employee", base_date="2026-12-31")
    hold = upload(admin, os.path.join(SAMPLE, "급여대장_2026-10_샘플.xlsx"), "payroll", period="2026-09",
                  publish="hold")
    later = upload(admin, os.path.join(SAMPLE, "급여대장_2026-10_샘플.xlsx"), "payroll", period="2026-12",
                   publish="later", publish_at="2099-01-01T09:00")
    c = first_login(app, "1009", world["temps"]["1009"])
    assert c.get(f"/d/{world['emp_id']}").status_code == 200 and c.get(f"/d/{newer}").status_code == 200
    home = c.get("/").data.decode()
    assert "2026-09" not in home and "2026-12</td>" not in home
    assert c.get(f"/d/{hold}").status_code == 404 and c.get(f"/download?ids={later}").status_code == 404
    post(admin, f"/admin/datasets/{hold}/publish", {"action": "now"})
    assert c.get(f"/d/{hold}").status_code == 200


# ---------------------------------------------------------------- 보안
def test_login_lockout(app, world):
    c = client_for(app)
    for _ in range(5):
        post(c, "/login", {"emp_no": "1003", "password": "wrong"})
    r = post(c, "/login", {"emp_no": "1003", "password": world["temps"]["1003"]})
    assert r.status_code == 200 and "잠겼습니다" in r.data.decode()


def test_csrf_required(app):
    c = app.test_client()
    assert c.post("/login", data={"emp_no": "9001", "password": ADMIN_PW}).status_code == 400


def test_non_admin_cannot_open_admin(app, world):
    c = first_login(app, "1009", world["temps"]["1009"])
    assert c.get("/admin/").status_code == 403
    assert c.get(f"/admin/datasets/{world['pay11']}/download").status_code == 403
    with app.app_context():
        assert get_db().execute("SELECT 1 FROM audit_log WHERE action = 'ACCESS_DENIED'").fetchone()


def test_deactivated_user_session_is_killed(app, world):
    c = first_login(app, "1003", world["temps"]["1003"])
    assert c.get("/").status_code == 200
    with app.app_context():
        uid = get_db().execute("SELECT id FROM users WHERE emp_no = '1003'").fetchone()["id"]
    post(world["admin"], f"/admin/users/{uid}", {"name": "박영업", "department": "영업1팀", "role_id": "3"})
    assert c.get("/").status_code == 302


def test_data_encrypted_at_rest(app, world):
    blob = b""
    for suffix in ("", "-wal"):
        p = app.config["DATABASE"] + suffix
        if os.path.exists(p):
            blob += open(p, "rb").read()
    assert "800315-1107919".encode() not in blob
    assert "4800000".encode() not in blob


def test_audit_export(app, world):
    r = world["admin"].get("/admin/logs/export")
    assert r.status_code == 200 and r.mimetype.endswith("sheet")


def test_migrates_old_database(tmp_path):
    inst = tmp_path / "old"
    inst.mkdir()
    conn = sqlite3.connect(inst / "hrportal.db")
    conn.execute("CREATE TABLE roles (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE,"
                 " description TEXT NOT NULL DEFAULT '', emp_scope TEXT NOT NULL DEFAULT 'none',"
                 " emp_default TEXT NOT NULL DEFAULT 'hide', pay_scope TEXT NOT NULL DEFAULT 'none',"
                 " pay_default TEXT NOT NULL DEFAULT 'hide')")
    conn.execute("INSERT INTO roles (name) VALUES ('기존그룹')")
    conn.commit()
    conn.close()
    app = create_app({"INSTANCE_PATH": str(inst), "TESTING": True})
    with app.app_context():
        row = get_db().execute("SELECT * FROM roles WHERE name = '기존그룹'").fetchone()
    assert row["require_reason"] == 1 and row["require_file_pw"] == 0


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
    with pytest.raises(ParseError, match="사번"):
        parse_upload(xlsx_bytes(["이름", "부서"], [["홍길동", "영업"]]), "x.xlsx")


def test_exported_excel_never_contains_formulas():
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
