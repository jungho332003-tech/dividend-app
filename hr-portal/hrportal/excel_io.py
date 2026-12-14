"""엑셀(.xlsx/.xls)·CSV 읽기와 권한별 결과 엑셀 만들기."""
import csv
import io
import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from decimal import Decimal

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .access import compact, is_id_like

MAX_ROWS = 50000
MAX_COLS = 300
SCAN_ROWS = 30  # 헤더(사번 컬럼)를 찾기 위해 살펴볼 상단 행 수

KEY_CANDIDATES = ("사번", "사원번호", "직원번호", "사원코드", "직원코드", "개인번호", "사원id", "사번(id)",
                  "empno", "empid", "employeeid", "employeeno", "id")
NAME_CANDIDATES = ("성명", "이름", "사원명", "직원명", "한글성명", "한글명", "name")
DEPT_CANDIDATES = ("부서", "부서명", "소속", "소속부서", "소속명", "팀", "팀명", "department", "dept")


class ParseError(ValueError):
    pass


@dataclass
class ParsedTable:
    columns: list
    rows: list
    key_column: str
    dept_column: str = None
    name_column: str = None
    sheet_name: str = ""
    header_row: int = 1
    sheet_names: list = field(default_factory=list)
    skipped_rows: int = 0


# ---------------------------------------------------------------- 값 정리
def convert_value(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d") if v.time() == time(0) else v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, time):
        return v.strftime("%H:%M")
    if isinstance(v, timedelta):
        return str(v)
    if isinstance(v, Decimal):
        v = float(v)
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return None
        if v.is_integer() and abs(v) < 1e15:
            return int(v)
        return round(v, 10)
    if isinstance(v, int):
        return v
    s = str(v).replace("\r\n", "\n").strip()
    if s.startswith("#") and s.upper() in ("#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!"):
        return None
    return s or None


_INT_RE = re.compile(r"^-?(0|[1-9]\d{0,2}(,\d{3})+|[1-9]\d*)$")
_FLOAT_RE = re.compile(r"^-?(0|[1-9]\d*)\.\d+$")


def _csv_value(s):
    s = s.strip()
    if not s:
        return None
    if _INT_RE.match(s) and len(s) < 16:
        return int(s.replace(",", ""))
    if _FLOAT_RE.match(s):
        return float(s)
    return s


def clean_header(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        v = convert_value(v)
    return re.sub(r"\s+", " ", str(v)).strip()


# ---------------------------------------------------------------- 파일 → 2차원 표
def _grid_xlsx(data, sheet):
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception as exc:
        raise ParseError("엑셀(xlsx) 파일을 열 수 없습니다. 파일이 손상되지 않았는지 확인하세요.") from exc
    try:
        names = wb.sheetnames
        ws = _pick_sheet(wb, names, sheet)
        ws.reset_dimensions()  # 일부 프로그램이 만든 파일의 잘못된 범위 정보 무시
        grid = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i > MAX_ROWS + SCAN_ROWS:
                raise ParseError(f"행이 너무 많습니다. (최대 {MAX_ROWS:,}행)")
            grid.append(list(row[:MAX_COLS]))
        return grid, ws.title, names
    finally:
        wb.close()


def _grid_xls(data, sheet):
    import xlrd

    try:
        book = xlrd.open_workbook(file_contents=data)
    except Exception as exc:
        raise ParseError(
            "엑셀(xls) 파일을 열 수 없습니다. 파일에 열기 암호가 설정되어 있다면 암호를 해제한 뒤 "
            "'Excel 통합 문서(*.xlsx)'로 저장해서 올려 주세요."
        ) from exc
    names = book.sheet_names()
    sh = _pick_sheet(book, names, sheet)
    if sh.nrows > MAX_ROWS + SCAN_ROWS:
        raise ParseError(f"행이 너무 많습니다. (최대 {MAX_ROWS:,}행)")
    grid = []
    for r in range(sh.nrows):
        row = []
        for c in range(min(sh.ncols, MAX_COLS)):
            cell = sh.cell(r, c)
            if cell.ctype == xlrd.XL_CELL_DATE:
                try:
                    row.append(xlrd.xldate.xldate_as_datetime(cell.value, book.datemode))
                except Exception:
                    row.append(cell.value)
            elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                row.append(None)
            elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                row.append(bool(cell.value))
            else:
                row.append(cell.value)
        grid.append(row)
    return grid, sh.name, names


def _grid_csv(data):
    for enc in ("utf-8-sig", "cp949"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ParseError("CSV 파일의 문자 인코딩을 알 수 없습니다. (UTF-8 또는 EUC-KR/CP949만 지원)")
    if text.lstrip().startswith("<"):
        raise _html_error()
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
    except csv.Error:
        dialect = csv.excel
    grid = []
    for i, row in enumerate(csv.reader(io.StringIO(text), dialect)):
        if i > MAX_ROWS + SCAN_ROWS:
            raise ParseError(f"행이 너무 많습니다. (최대 {MAX_ROWS:,}행)")
        grid.append([_csv_value(v) for v in row[:MAX_COLS]])
    return grid, "CSV", ["CSV"]


def _html_error():
    return ParseError(
        "이 파일은 확장자는 엑셀이지만 실제로는 HTML(웹페이지) 형식입니다. 엑셀에서 연 다음 "
        "'다른 이름으로 저장 → Excel 통합 문서(*.xlsx)'로 저장해서 올려 주세요."
    )


def _pick_sheet(book, names, sheet):
    if not sheet:
        return book[names[0]] if hasattr(book, "sheetnames") else book.sheet_by_index(0)
    sheet = sheet.strip()
    if sheet in names:
        return book[sheet] if hasattr(book, "sheetnames") else book.sheet_by_name(sheet)
    if sheet.isdigit() and 1 <= int(sheet) <= len(names):
        name = names[int(sheet) - 1]
        return book[name] if hasattr(book, "sheetnames") else book.sheet_by_name(name)
    raise ParseError(f"'{sheet}' 시트를 찾을 수 없습니다. (시트 목록: {', '.join(names)})")


def read_grid(data, filename, sheet=None):
    head = data[:8]
    if head.startswith(b"PK\x03\x04"):
        return _grid_xlsx(data, sheet)
    if head.startswith(b"\xD0\xCF\x11\xE0"):
        if filename.lower().endswith((".xlsx", ".xlsm")):
            raise ParseError("열기 암호가 설정된 엑셀 파일입니다. 암호를 해제한 뒤 다시 올려 주세요.")
        return _grid_xls(data, sheet)
    stripped = data[:2048].lstrip(b"\xef\xbb\xbf \t\r\n").lower()
    if stripped.startswith((b"<", b"<!doctype", b"<html", b"<table")):
        raise _html_error()
    if filename.lower().endswith((".csv", ".txt")):
        return _grid_csv(data)
    raise ParseError("지원하지 않는 파일 형식입니다. 엑셀(.xlsx, .xls) 또는 CSV 파일을 올려 주세요.")


# ---------------------------------------------------------------- 헤더 인식
def _find_header_row(grid, key_column):
    targets = {compact(key_column)} if key_column else set(KEY_CANDIDATES)
    for i, row in enumerate(grid[:SCAN_ROWS]):
        if any(compact(v) in targets for v in row if v is not None):
            return i
    return None


def _last_nonempty(row):
    for i in range(len(row) - 1, -1, -1):
        if row[i] is not None and str(row[i]).strip() != "":
            return i
    return -1


def _is_subheader(row, key_idx):
    """'지급내역/공제내역' 같은 2단 머리글의 아래쪽 행인지 판단."""
    if row is None or (key_idx < len(row) and row[key_idx] not in (None, "")):
        return False
    vals = [v for v in row if v is not None and str(v).strip() != ""]
    return len(vals) >= 2 and all(isinstance(v, str) for v in vals)


def _build_names(top, sub, width):
    names = []
    group = ""
    raw = []
    for i in range(width):
        t = clean_header(top[i]) if i < len(top) else ""
        s = clean_header(sub[i]) if sub is not None and i < len(sub) else ""
        if t:
            group = t
        raw.append((s or t, group if s and group and group != s else ""))
    counts = {}
    for name, _ in raw:
        counts[name] = counts.get(name, 0) + 1
    seen = set()
    for i, (name, grp) in enumerate(raw):
        if not name:
            name = f"열{get_column_letter(i + 1)}"
        elif counts.get(name, 0) > 1 and grp:
            name = f"{grp} {name}"
        base, n = name, 2
        while name in seen:
            name = f"{base}_{n}"
            n += 1
        seen.add(name)
        names.append(name)
    return names


def _match_column(names, wanted, candidates):
    if wanted:
        w = compact(wanted)
        for n in names:
            if compact(n) == w:
                return n
        return None
    for cand in candidates:
        for n in names:
            if compact(n) == cand:
                return n
    return None


def parse_upload(data, filename, sheet=None, header_row=None, key_column=None, dept_column=None):
    grid, sheet_name, sheet_names = read_grid(data, filename, sheet)
    if not grid:
        raise ParseError("시트가 비어 있습니다.")

    if header_row:
        hi = header_row - 1
        if hi < 0 or hi >= len(grid):
            raise ParseError(f"헤더 행 번호({header_row})가 시트 범위를 벗어났습니다.")
    else:
        hi = _find_header_row(grid, key_column)
        if hi is None:
            what = f"'{key_column}'" if key_column else "사번(사원번호) 컬럼"
            raise ParseError(
                f"상단 {SCAN_ROWS}행 안에서 {what}을(를) 찾지 못했습니다. "
                "업로드 화면의 '고급 설정'에서 헤더 행 번호와 사번 컬럼명을 지정해 주세요."
            )

    top = grid[hi]
    key_pos = next(
        (i for i, v in enumerate(top) if compact(v) in ({compact(key_column)} if key_column else set(KEY_CANDIDATES))),
        0,
    )
    sub = None
    if not header_row and hi + 1 < len(grid) and _is_subheader(grid[hi + 1], key_pos):
        sub = grid[hi + 1]
    body = grid[hi + (2 if sub is not None else 1):]

    width = max([_last_nonempty(top), _last_nonempty(sub or [])] + [_last_nonempty(r) for r in body]) + 1
    width = min(width, MAX_COLS)
    names = _build_names(top, sub, width)

    key_col = _match_column(names, key_column, KEY_CANDIDATES)
    if key_col is None:
        raise ParseError(
            f"사번 컬럼{f' {key_column!r}' if key_column else ''}을(를) 찾지 못했습니다. "
            f"(인식된 컬럼: {', '.join(names[:40])})"
        )
    dept_col = _match_column(names, dept_column, DEPT_CANDIDATES)
    if dept_column and dept_col is None:
        raise ParseError(f"부서 컬럼 '{dept_column}'을(를) 찾지 못했습니다.")
    name_col = _match_column(names, None, NAME_CANDIDATES)
    key_idx = names.index(key_col)

    rows, skipped = [], 0
    for raw in body:
        vals = [convert_value(raw[i]) if i < len(raw) else None for i in range(width)]
        if all(v is None for v in vals):
            continue
        if compact(vals[key_idx]) == compact(key_col):  # 페이지마다 반복된 머리글 행
            skipped += 1
            continue
        rows.append(vals)
    if not rows:
        raise ParseError("헤더 아래에 데이터 행이 없습니다.")
    if len(rows) > MAX_ROWS:
        raise ParseError(f"행이 너무 많습니다. (최대 {MAX_ROWS:,}행)")

    # 머리글도 데이터도 없는 빈 열 제거
    keep = [
        i for i, n in enumerate(names)
        if not (n.startswith("열") and re.fullmatch(r"열[A-Z]+", n) and all(r[i] is None for r in rows))
    ]
    if len(keep) != len(names):
        names = [names[i] for i in keep]
        rows = [[r[i] for i in keep] for r in rows]

    return ParsedTable(
        columns=names, rows=rows, key_column=key_col, dept_column=dept_col, name_column=name_col,
        sheet_name=sheet_name, header_row=hi + 1, sheet_names=sheet_names, skipped_rows=skipped,
    )


# ---------------------------------------------------------------- 결과 엑셀 만들기
_THIN = Side(style="thin", color="B7C3D0")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEAD_FILL = PatternFill("solid", fgColor="DCE6F1")


def _text_width(value):
    s = str(value) if value is not None else ""
    longest = max((sum(2 if ord(ch) > 127 else 1 for ch in line) for line in s.split("\n")), default=0)
    return longest


def build_xlsx(title, subtitle, columns, rows, footer=""):
    """권한에 맞게 걸러진 표를 엑셀로. 1행짜리(본인 자료)는 명세서처럼 세로로 배치."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "자료"[:31]
    wb.properties.title = title
    wb.properties.creator = "인사포털"

    _put(ws, 1, 1, title).font = Font(size=14, bold=True)
    _put(ws, 2, 1, subtitle)
    ws["A2"].font = Font(size=9, color="666666")

    if len(rows) == 1:
        ws.title = "명세"
        heads = ("항목", "내용")
        for c, h in enumerate(heads, start=1):
            cell = _put(ws, 4, c, h)
            cell.font, cell.fill, cell.border = Font(bold=True), _HEAD_FILL, _BORDER
            cell.alignment = Alignment(horizontal="center")
        for r, (col, val) in enumerate(zip(columns, rows[0]), start=5):
            a = _put(ws, r, 1, col)
            b = _put(ws, r, 2, val)
            a.font, a.fill, a.border, b.border = Font(bold=True), PatternFill("solid", fgColor="F3F6FA"), _BORDER, _BORDER
            _number_format(b, col, val)
        ws.column_dimensions["A"].width = min(max([_text_width(c) for c in columns] + [8]) + 4, 40)
        ws.column_dimensions["B"].width = min(max([_text_width(v) for v in rows[0]] + [20]) + 4, 60)
    else:
        header_row = 4
        for c, h in enumerate(columns, start=1):
            cell = _put(ws, header_row, c, h)
            cell.font, cell.fill, cell.border = Font(bold=True), _HEAD_FILL, _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r, row in enumerate(rows, start=header_row + 1):
            for c, val in enumerate(row, start=1):
                cell = _put(ws, r, c, val)
                cell.border = _BORDER
                _number_format(cell, columns[c - 1], val)
        for c, h in enumerate(columns, start=1):
            sample = [h] + [row[c - 1] for row in rows[:500]]
            width = max(_text_width(v) for v in sample) + 2
            ws.column_dimensions[get_column_letter(c)].width = max(6, min(width, 50))
        if columns:
            ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
            ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(columns))}{header_row + len(rows)}"

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if footer:
        ws.oddFooter.left.text = footer
    ws.oddFooter.right.text = "&P / &N"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _put(ws, row, col, value):
    """값 쓰기. '='로 시작하는 문자열이 수식으로 실행되지 않도록 항상 텍스트로 저장."""
    cell = ws.cell(row=row, column=col, value=value)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"
    return cell


def _number_format(cell, column, value):
    if isinstance(value, bool):
        return
    if isinstance(value, int) and not is_id_like(column):
        cell.number_format = "#,##0"
    elif isinstance(value, float) and not is_id_like(column):
        cell.number_format = "#,##0.##"
