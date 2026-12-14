"""체험용 샘플 사원대장·급여대장 엑셀 만들기.

    python tools/make_sample.py        → sample/ 폴더에 3개 파일 생성

※ 모든 인적사항은 가상의 데이터입니다.
※ 급여대장의 공제액은 화면 확인용 '예시 계산'입니다. 소득세는 간이세액표가 아닌 임의 비율이므로
  실제 급여 계산에 사용하지 마세요.
"""
import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "sample")

EMPLOYEES = [
    # 사번, 성명, 부서, 직급, 입사일, 생년월일, 성별, 기본급, 직책수당
    ("1001", "김인사", "인사팀", "팀장", "2015-03-02", "800315", 1, 4800000, 300000),
    ("1002", "이급여", "인사팀", "대리", "2020-07-01", "930521", 2, 3300000, 0),
    ("1003", "박영업", "영업1팀", "팀장", "2013-01-07", "780102", 1, 5200000, 300000),
    ("1004", "최매출", "영업1팀", "과장", "2018-04-02", "880911", 2, 4000000, 0),
    ("1005", "정고객", "영업1팀", "사원", "2024-01-02", "990707", 1, 2900000, 0),
    ("1006", "강개발", "개발팀", "팀장", "2016-09-01", "850228", 1, 5500000, 300000),
    ("1007", "윤코드", "개발팀", "선임", "2019-02-11", "910404", 2, 4300000, 0),
    ("1008", "장서버", "개발팀", "사원", "2023-07-03", "970830", 1, 3200000, 0),
    ("1009", "임회계", "재무팀", "차장", "2014-05-12", "830617", 2, 4700000, 0),
    ("1010", "한예산", "재무팀", "사원", "2025-03-04", "000112", 4, 2800000, 0),
]

# 2026년 근로자 부담 요율 (예시 계산용)
NPS_RATE = 0.0475                 # 국민연금 9.5%의 절반
NPS_MAX_BASE = 6_370_000          # 국민연금 기준소득월액 상한(2025.7~2026.6)
NHI_RATE = 0.03595                # 건강보험 7.19%의 절반
LTC_RATIO = 0.9448 / 7.19         # 장기요양보험료 = 건강보험료 × 13.14%
EI_RATE = 0.009                   # 고용보험(실업급여) 근로자 0.9%
MEAL = 200_000                    # 식대 비과세 한도(월 20만원)


def floor10(x):
    return int(x) // 10 * 10


def employee_register(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "사원대장"
    ws["A1"] = "사 원 대 장"
    ws["A1"].font = Font(size=16, bold=True)
    ws["A2"] = "기준일: 2026-12-01 / (주)샘플컴퍼니"
    head = ["사번", "성명", "부서", "직급", "입사일", "주민등록번호", "휴대폰", "이메일", "주소", "내선번호",
            "급여계좌", "재직상태"]
    ws.append([])
    ws.append(head)
    for i, (no, name, dept, grade, joined, birth, sex, *_rest) in enumerate(EMPLOYEES, start=1):
        ws.append([
            int(no), name, dept, grade, joined, f"{birth}-{sex}{100000 + i * 7919 % 900000:06d}",
            f"010-{2000 + i * 37:04d}-{5000 + i * 113:04d}", f"user{no}@sample.co.kr",
            f"서울특별시 중구 세종대로 {10 + i}길 {i * 3}", f"{200 + i}",
            f"110-{300 + i:03d}-{400000 + i * 1234:06d}", "재직",
        ])
    for col, w in zip("ABCDEFGHIJKL", (8, 8, 10, 8, 12, 16, 15, 22, 34, 9, 18, 9)):
        ws.column_dimensions[col].width = w
    wb.save(path)


def payroll_register(path, month):
    wb = Workbook()
    ws = wb.active
    ws.title = f"{month}월"
    ws["A1"] = f"2026년 {month}월 급여대장"
    ws["A1"].font = Font(size=16, bold=True)
    ws["A2"] = "지급일: 2026-%02d-25 / 단위: 원" % month
    # 2단 머리글: 지급내역 / 공제내역 그룹
    pay_items = ["기본급", "직책수당", "식대(비과세)", "연장근로수당", "지급합계"]
    ded_items = ["국민연금", "건강보험", "장기요양보험", "고용보험", "소득세", "지방소득세", "공제합계"]
    ws.append([])
    ws.append(["사번", "성명", "부서", "지급내역"] + [None] * (len(pay_items) - 1) + ["공제내역"]
              + [None] * (len(ded_items) - 1) + ["실지급액", "연장근로시간", "인사메모"])
    ws.append([None, None, None] + pay_items + ded_items + [None, None, None])
    ws.merge_cells(start_row=4, start_column=4, end_row=4, end_column=3 + len(pay_items))
    ws.merge_cells(start_row=4, start_column=4 + len(pay_items), end_row=4, end_column=3 + len(pay_items) + len(ded_items))
    last = 3 + len(pay_items) + len(ded_items)
    for col in (1, 2, 3, last + 1, last + 2, last + 3):
        ws.merge_cells(start_row=4, start_column=col, end_row=5, end_column=col)
    for row in ws.iter_rows(min_row=4, max_row=5):
        for c in row:
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.font = Font(bold=True)

    totals = [0] * (len(pay_items) + len(ded_items) + 1)
    for i, (no, name, dept, _g, _j, _b, _s, base, duty) in enumerate(EMPLOYEES):
        ot_hours = (i * 3 + month) % 12
        overtime = floor10(base / 209 * 1.5 * ot_hours)        # 통상시급 × 1.5 × 시간 (예시)
        gross = base + duty + MEAL + overtime
        taxable = gross - MEAL
        nps = floor10(min(taxable, NPS_MAX_BASE) * NPS_RATE)
        nhi = floor10(taxable * NHI_RATE)
        ltc = floor10(nhi * LTC_RATIO)
        ei = floor10(taxable * EI_RATE)
        income_tax = floor10(taxable * 0.03)                   # 예시값 (간이세액표 아님)
        local_tax = floor10(income_tax * 0.1)
        ded = nps + nhi + ltc + ei + income_tax + local_tax
        values = [base, duty, MEAL, overtime, gross, nps, nhi, ltc, ei, income_tax, local_tax, ded, gross - ded]
        totals = [t + v for t, v in zip(totals, values)]
        memo = "연장근로 사전승인 확인 필요" if ot_hours >= 10 else None  # 인사팀 내부 메모(직원 비공개 예시)
        ws.append([int(no), name, dept] + values + [ot_hours, memo])
    ws.append(["합계", None, None] + totals + [None, None])
    ws.column_dimensions["R"].width = 26
    for c in "DEFGHIJKLMNOPQ":
        ws.column_dimensions[c].width = 13
    wb.save(path)


def main():
    os.makedirs(OUT, exist_ok=True)
    files = {
        "사원대장_샘플.xlsx": lambda p: employee_register(p),
        "급여대장_2026-10_샘플.xlsx": lambda p: payroll_register(p, 10),
        "급여대장_2026-11_샘플.xlsx": lambda p: payroll_register(p, 11),
    }
    for name, make in files.items():
        path = os.path.join(OUT, name)
        make(path)
        print("생성:", path)


if __name__ == "__main__":
    sys.exit(main())
