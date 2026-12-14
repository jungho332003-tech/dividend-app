"""권한 판단: 어떤 행(본인/부서/전체)과 어떤 컬럼(표시/마스킹/숨김)을 보여줄지 결정."""
import json
import re

KINDS = {"employee": "사원대장", "payroll": "급여대장"}
SCOPES = {"none": "접근 불가", "self": "본인 것만", "dept": "본인 + 소속(관리) 부서", "all": "전체 직원"}
LEVELS = {"show": "표시", "mask": "마스킹", "hide": "숨김"}

_PREFIX = {"employee": "emp", "payroll": "pay"}

SENSITIVE_HINTS = ("주민", "외국인등록", "여권", "운전면허", "계좌", "건강정보", "건강상태", "병력", "장애",
                   "병역", "종교", "노조", "징계", "범죄", "질병")
PERSONAL_HINTS = ("주소", "연락처", "전화", "휴대", "핸드폰", "이메일", "email", "e-mail", "메일",
                  "생년월일", "생일", "가족", "부양", "배우자", "자녀", "비상연락")
NAME_HINTS = ("성명", "이름", "사원명", "직원명", "한글명")
# 숫자여도 천단위 쉼표를 붙이지 않을 컬럼 (사번 1001 → 1,001 방지)
ID_HINTS = ("번호", "코드", "사번", "id", "연도", "년도", "우편", "전화", "연락처", "내선", "휴대",
            "핸드폰", "기수", "학번", "호봉")


def compact(value):
    return re.sub(r"\s+", "", str(value)).lower() if value is not None else ""


def role_scope(role, kind):
    return role[f"{_PREFIX[kind]}_scope"] if role is not None else "none"


def role_default(role, kind):
    return role[f"{_PREFIX[kind]}_default"]


def column_tag(column):
    c = compact(column)
    if any(h in c for h in SENSITIVE_HINTS):
        return "sensitive"
    if any(h in c for h in PERSONAL_HINTS):
        return "personal"
    return ""


def is_id_like(column):
    c = compact(column)
    return any(h in c for h in ID_HINTS)


def norm_key(value):
    """사번 비교용 정규화: 공백 제거, 대소문자 무시, 숫자 사번의 앞자리 0 무시."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = str(value).strip().upper()
    if re.fullmatch(r"\d+", s):
        s = s.lstrip("0") or "0"
    return s


def norm_text(value):
    return re.sub(r"\s+", " ", str(value)).strip() if value is not None else ""


def dataset_columns(ds):
    return json.loads(ds["columns_json"])


def default_level(role, kind, column):
    """설정하지 않은 컬럼의 공개 수준. 주민번호·계좌 같은 민감 컬럼은 기본값이 '표시'여도 마스킹."""
    level = role_default(role, kind)
    if level == "show" and column_tag(column) == "sensitive":
        return "mask"
    return level


def column_levels(conn, role, kind, columns):
    """컬럼별 공개 수준. 명시적으로 설정하지 않은 컬럼은 권한그룹의 기본값을 따름."""
    if role is None:
        return {c: "hide" for c in columns}
    explicit = {
        r["column_name"]: r["level"]
        for r in conn.execute(
            "SELECT column_name, level FROM column_perms WHERE role_id = ? AND kind = ?",
            (role["id"], kind),
        )
    }
    return {c: explicit[c] if c in explicit else default_level(role, kind, c) for c in columns}


def user_departments(user):
    managed = [norm_text(d) for d in (user["managed_depts"] or "").split(",") if norm_text(d)]
    if managed:
        return set(managed)
    return {norm_text(user["department"])} if norm_text(user["department"]) else set()


def visible_row_indices(conn, user, role, ds, rows):
    scope = role_scope(role, ds["kind"])
    if scope == "none":
        return []
    if scope == "all":
        return list(range(len(rows)))
    cols = dataset_columns(ds)
    key_idx = cols.index(ds["key_column"])
    me = norm_key(user["emp_no"])
    if scope == "self":
        return [i for i, r in enumerate(rows) if norm_key(r[key_idx]) == me]

    # dept: 대장에 부서 컬럼이 있으면 그 값으로, 없으면 사용자 계정의 부서 정보로 판단
    depts = user_departments(user)
    if ds["dept_column"] and ds["dept_column"] in cols:
        d_idx = cols.index(ds["dept_column"])

        def in_scope(r):
            return norm_text(r[d_idx]) in depts
    else:
        members = set()
        if depts:
            marks = ",".join("?" * len(depts))
            members = {
                norm_key(r["emp_no"])
                for r in conn.execute(f"SELECT emp_no FROM users WHERE department IN ({marks})", tuple(depts))
            }

        def in_scope(r):
            return norm_key(r[key_idx]) in members

    return [i for i, r in enumerate(rows) if norm_key(r[key_idx]) == me or in_scope(r)]


def project(conn, user, role, ds, rows):
    """권한에 맞게 잘라낸 (컬럼목록, 행목록)을 반환."""
    cols = dataset_columns(ds)
    levels = column_levels(conn, role, ds["kind"], cols)
    keep = [i for i, c in enumerate(cols) if levels[c] != "hide"]
    out_cols = [cols[i] for i in keep]
    out_rows = []
    for ri in visible_row_indices(conn, user, role, ds, rows):
        row = rows[ri]
        out_rows.append(
            [mask_value(row[i], cols[i]) if levels[cols[i]] == "mask" else row[i] for i in keep]
        )
    return out_cols, out_rows


# ---------------------------------------------------------------- 마스킹
_RRN = re.compile(r"^(\d{6})\s*-?\s*(\d)\d{6}$")              # 주민/외국인등록번호
_PHONE = re.compile(r"^(0\d{1,2})[-.\s]?(\d{3,4})[-.\s]?(\d{4})$")
_EMAIL = re.compile(r"^([^@\s]+)@(\S+)$")
_DATE = re.compile(r"^(\d{4})[-./](\d{1,2})[-./](\d{1,2})$")


def mask_value(value, column=""):
    if value is None or value == "":
        return value
    if isinstance(value, bool):
        return "***"
    if isinstance(value, (int, float)) and not _looks_like_id(column):
        return "***"  # 금액 등 숫자
    s = str(value).strip()
    m = _RRN.match(s)
    if m:
        return f"{m.group(1)}-{m.group(2)}******"
    m = _PHONE.match(s)
    if m:
        return f"{m.group(1)}-****-{m.group(3)}"
    m = _EMAIL.match(s)
    if m:
        local = m.group(1)
        return local[:2] + "*" * max(len(local) - 2, 1) + "@" + m.group(2)
    m = _DATE.match(s)
    if m:
        return f"{m.group(1)}-**-**"
    c = compact(column)
    if any(h in c for h in NAME_HINTS):
        if len(s) <= 2:
            return s[0] + "*"
        return s[0] + "*" * (len(s) - 2) + s[-1]
    if "주소" in c:
        parts = s.split()
        if len(parts) > 2:
            return " ".join(parts[:2]) + " ****"
    digits = re.sub(r"\D", "", s)
    if len(digits) >= 8 and re.fullmatch(r"[\d\-\s]+", s):  # 계좌번호 등: 끝 4자리만 남김
        keep_from = len(digits) - 4
        out, seen = [], 0
        for ch in s:
            if ch.isdigit():
                out.append(ch if seen >= keep_from else "*")
                seen += 1
            else:
                out.append(ch)
        return "".join(out)
    keep = max(1, len(s) // 3)
    return s[:keep] + "*" * (len(s) - keep)


def _looks_like_id(column):
    return is_id_like(column) and not any(h in compact(column) for h in ("금액", "액", "수당", "급"))


# ---------------------------------------------------------------- 표시 형식
def cell_class(value, column=""):
    """금액 등 숫자는 오른쪽 정렬, 사번·코드 같은 숫자는 일반 텍스트처럼."""
    if isinstance(value, (int, float)) and not isinstance(value, bool) and not is_id_like(column):
        return "num"
    return ""


def fmt_value(value, column=""):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "Y" if value else "N"
    if isinstance(value, int) and not is_id_like(column):
        return f"{value:,}"
    if isinstance(value, float):
        if is_id_like(column):
            return f"{value:g}"
        return f"{value:,.2f}".rstrip("0").rstrip(".")
    return str(value)
