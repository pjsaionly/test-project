"""
가계부 엑셀 파일 생성기
월별 수입/지출을 기록하고 자동으로 합계를 계산합니다.
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
import datetime


# ── 색상 팔레트 ──────────────────────────────────────────────
HEADER_FILL   = PatternFill("solid", fgColor="2E75B6")   # 진파랑
INCOME_FILL   = PatternFill("solid", fgColor="E2EFDA")   # 연초록
EXPENSE_FILL  = PatternFill("solid", fgColor="FCE4D6")   # 연빨강
SUMMARY_FILL  = PatternFill("solid", fgColor="FFF2CC")   # 연노랑
BALANCE_FILL  = PatternFill("solid", fgColor="DDEBF7")   # 연파랑
SUBHEAD_FILL  = PatternFill("solid", fgColor="BDD7EE")   # 중간파랑

WHITE_FONT    = Font(name="맑은 고딕", bold=True, color="FFFFFF", size=11)
BOLD_FONT     = Font(name="맑은 고딕", bold=True, size=10)
NORMAL_FONT   = Font(name="맑은 고딕", size=10)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left",   vertical="center")
RIGHT  = Alignment(horizontal="right",  vertical="center")

THIN = Side(style="thin", color="AAAAAA")
MED  = Side(style="medium", color="555555")
THIN_BORDER   = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MEDIUM_BORDER = Border(left=MED,  right=MED,  top=MED,  bottom=MED)

KRW = '#,##0'           # 한국 원화 형식


def set_cell(ws, row, col, value=None, font=None, fill=None,
             alignment=None, border=None, number_format=None):
    cell = ws.cell(row=row, column=col)
    if value is not None:
        cell.value = value
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if alignment:
        cell.alignment = alignment
    if border:
        cell.border = border
    if number_format:
        cell.number_format = number_format
    return cell


def style_range(ws, row_start, col_start, row_end, col_end,
                font=None, fill=None, alignment=None, border=None,
                number_format=None):
    for r in range(row_start, row_end + 1):
        for c in range(col_start, col_end + 1):
            set_cell(ws, r, c, font=font, fill=fill,
                     alignment=alignment, border=border,
                     number_format=number_format)


# ══════════════════════════════════════════════════════════════
#  월별 시트 생성
# ══════════════════════════════════════════════════════════════
def create_monthly_sheet(wb, year, month):
    month_name = f"{year}년 {month:02d}월"
    ws = wb.create_sheet(title=month_name)

    # 열 너비
    col_widths = {"A": 5, "B": 14, "C": 18, "D": 16, "E": 14, "F": 22}
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    # 행 높이
    ws.row_dimensions[1].height = 36
    ws.row_dimensions[2].height = 20

    # ── 제목 ─────────────────────────────────────────────────
    ws.merge_cells("A1:F1")
    set_cell(ws, 1, 1, f"💰 {month_name} 가계부",
             font=Font(name="맑은 고딕", bold=True, color="FFFFFF", size=16),
             fill=HEADER_FILL, alignment=CENTER)

    ws.merge_cells("A2:F2")
    set_cell(ws, 2, 1, f"작성일: {datetime.date.today().strftime('%Y-%m-%d')}",
             font=Font(name="맑은 고딕", italic=True, color="555555", size=9),
             alignment=CENTER)

    # ── 수입 섹션 ─────────────────────────────────────────────
    income_start = 4
    income_headers = ["번호", "날짜", "항목", "카테고리", "금액(원)", "메모"]
    income_categories = [
        "급여", "부업/프리랜서", "이자/배당", "용돈", "기타수입"
    ]

    ws.merge_cells(f"A{income_start}:F{income_start}")
    set_cell(ws, income_start, 1, "▶ 수입",
             font=WHITE_FONT,
             fill=PatternFill("solid", fgColor="375623"),
             alignment=CENTER)
    ws.row_dimensions[income_start].height = 22

    r = income_start + 1
    for i, h in enumerate(income_headers, 1):
        set_cell(ws, r, i, h,
                 font=Font(name="맑은 고딕", bold=True, color="FFFFFF", size=10),
                 fill=PatternFill("solid", fgColor="548235"),
                 alignment=CENTER, border=THIN_BORDER)
    ws.row_dimensions[r].height = 20
    header_row = r

    # 수입 데이터 행 (10행)
    for i in range(1, 11):
        r += 1
        ws.row_dimensions[r].height = 18
        set_cell(ws, r, 1, i, font=NORMAL_FONT,
                 fill=INCOME_FILL, alignment=CENTER, border=THIN_BORDER)
        for c in range(2, 6):
            set_cell(ws, r, c, font=NORMAL_FONT,
                     fill=INCOME_FILL, alignment=CENTER if c != 3 else LEFT,
                     border=THIN_BORDER,
                     number_format=KRW if c == 5 else None)
        set_cell(ws, r, 6, font=NORMAL_FONT,
                 fill=INCOME_FILL, alignment=LEFT, border=THIN_BORDER)

    # 수입 합계
    r += 1
    income_total_row = r
    ws.row_dimensions[r].height = 22
    ws.merge_cells(f"A{r}:D{r}")
    set_cell(ws, r, 1, "수입 합계", font=BOLD_FONT,
             fill=PatternFill("solid", fgColor="A9D18E"),
             alignment=CENTER, border=THIN_BORDER)
    set_cell(ws, r, 5,
             f"=SUM(E{header_row+1}:E{r-1})",
             font=Font(name="맑은 고딕", bold=True, color="375623", size=11),
             fill=PatternFill("solid", fgColor="A9D18E"),
             alignment=RIGHT, border=THIN_BORDER, number_format=KRW)
    set_cell(ws, r, 6, font=NORMAL_FONT,
             fill=PatternFill("solid", fgColor="A9D18E"), border=THIN_BORDER)

    # ── 지출 섹션 ─────────────────────────────────────────────
    expense_start = r + 2
    expense_categories = [
        "식비", "교통/주유", "통신/인터넷", "공과금/관리비",
        "의류/쇼핑", "의료/건강", "문화/여가", "교육",
        "저축/투자", "기타지출"
    ]

    ws.merge_cells(f"A{expense_start}:F{expense_start}")
    set_cell(ws, expense_start, 1, "▶ 지출",
             font=WHITE_FONT,
             fill=PatternFill("solid", fgColor="C00000"),
             alignment=CENTER)
    ws.row_dimensions[expense_start].height = 22

    r = expense_start + 1
    for i, h in enumerate(income_headers, 1):
        set_cell(ws, r, i, h,
                 font=Font(name="맑은 고딕", bold=True, color="FFFFFF", size=10),
                 fill=PatternFill("solid", fgColor="FF0000"),
                 alignment=CENTER, border=THIN_BORDER)
    ws.row_dimensions[r].height = 20
    exp_header_row = r

    # 지출 데이터 행 (15행)
    for i in range(1, 16):
        r += 1
        ws.row_dimensions[r].height = 18
        set_cell(ws, r, 1, i, font=NORMAL_FONT,
                 fill=EXPENSE_FILL, alignment=CENTER, border=THIN_BORDER)
        for c in range(2, 6):
            set_cell(ws, r, c, font=NORMAL_FONT,
                     fill=EXPENSE_FILL, alignment=CENTER if c != 3 else LEFT,
                     border=THIN_BORDER,
                     number_format=KRW if c == 5 else None)
        set_cell(ws, r, 6, font=NORMAL_FONT,
                 fill=EXPENSE_FILL, alignment=LEFT, border=THIN_BORDER)

    # 지출 합계
    r += 1
    expense_total_row = r
    ws.row_dimensions[r].height = 22
    ws.merge_cells(f"A{r}:D{r}")
    set_cell(ws, r, 1, "지출 합계", font=BOLD_FONT,
             fill=PatternFill("solid", fgColor="FF9999"),
             alignment=CENTER, border=THIN_BORDER)
    set_cell(ws, r, 5,
             f"=SUM(E{exp_header_row+1}:E{r-1})",
             font=Font(name="맑은 고딕", bold=True, color="C00000", size=11),
             fill=PatternFill("solid", fgColor="FF9999"),
             alignment=RIGHT, border=THIN_BORDER, number_format=KRW)
    set_cell(ws, r, 6, font=NORMAL_FONT,
             fill=PatternFill("solid", fgColor="FF9999"), border=THIN_BORDER)

    # ── 잔액 요약 ─────────────────────────────────────────────
    r += 2
    ws.row_dimensions[r].height = 28
    ws.merge_cells(f"A{r}:B{r}")
    set_cell(ws, r, 1, "이번 달 요약", font=WHITE_FONT,
             fill=HEADER_FILL, alignment=CENTER, border=THIN_BORDER)
    set_cell(ws, r, 3, "수입", font=BOLD_FONT,
             fill=BALANCE_FILL, alignment=CENTER, border=THIN_BORDER)
    set_cell(ws, r, 4, f"=E{income_total_row}",
             font=Font(name="맑은 고딕", bold=True, color="375623", size=11),
             fill=INCOME_FILL, alignment=RIGHT,
             border=THIN_BORDER, number_format=KRW)
    set_cell(ws, r, 5, "지출", font=BOLD_FONT,
             fill=BALANCE_FILL, alignment=CENTER, border=THIN_BORDER)
    set_cell(ws, r, 6, f"=E{expense_total_row}",
             font=Font(name="맑은 고딕", bold=True, color="C00000", size=11),
             fill=EXPENSE_FILL, alignment=RIGHT,
             border=THIN_BORDER, number_format=KRW)

    r += 1
    ws.row_dimensions[r].height = 30
    ws.merge_cells(f"A{r}:B{r}")
    set_cell(ws, r, 1, "잔액 (수입 - 지출)", font=BOLD_FONT,
             fill=SUMMARY_FILL, alignment=CENTER, border=MEDIUM_BORDER)
    ws.merge_cells(f"C{r}:F{r}")
    set_cell(ws, r, 3,
             f"=E{income_total_row}-E{expense_total_row}",
             font=Font(name="맑은 고딕", bold=True, size=14),
             fill=SUMMARY_FILL, alignment=RIGHT,
             border=MEDIUM_BORDER, number_format=KRW)

    # ── 드롭다운 유효성 검사 (카테고리) ───────────────────────
    from openpyxl.worksheet.datavalidation import DataValidation

    inc_cat_str = '"' + ",".join(income_categories) + '"'
    inc_dv = DataValidation(type="list", formula1=inc_cat_str, allow_blank=True)
    inc_dv.sqref = f"D{income_start+2}:D{income_total_row-1}"
    ws.add_data_validation(inc_dv)

    exp_cat_str = '"' + ",".join(expense_categories) + '"'
    exp_dv = DataValidation(type="list", formula1=exp_cat_str, allow_blank=True)
    exp_dv.sqref = f"D{expense_start+2}:D{expense_total_row-1}"
    ws.add_data_validation(exp_dv)

    # 날짜 유효성 검사
    date_dv = DataValidation(type="date", allow_blank=True)
    date_dv.sqref = (
        f"B{income_start+2}:B{income_total_row-1} "
        f"B{expense_start+2}:B{expense_total_row-1}"
    )
    ws.add_data_validation(date_dv)

    # 인쇄 설정
    ws.print_title_rows = "1:2"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = 9   # A4

    return ws, income_total_row, expense_total_row


# ══════════════════════════════════════════════════════════════
#  연간 요약 시트
# ══════════════════════════════════════════════════════════════
def create_summary_sheet(wb, year, monthly_refs):
    ws = wb.create_sheet(title=f"{year}년 연간요약", index=0)

    col_widths = {"A": 14, "B": 16, "C": 16, "D": 16, "E": 18}
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    # 제목
    ws.merge_cells("A1:E1")
    set_cell(ws, 1, 1, f"📊 {year}년 연간 가계부 요약",
             font=Font(name="맑은 고딕", bold=True, color="FFFFFF", size=16),
             fill=HEADER_FILL, alignment=CENTER)
    ws.row_dimensions[1].height = 40

    # 헤더
    headers = ["월", "수입 합계", "지출 합계", "잔액", "저축률(%)"]
    r = 3
    ws.row_dimensions[r].height = 22
    for i, h in enumerate(headers, 1):
        set_cell(ws, r, i, h,
                 font=Font(name="맑은 고딕", bold=True, color="FFFFFF", size=10),
                 fill=SUBHEAD_FILL, alignment=CENTER, border=THIN_BORDER)

    # 월별 데이터 행
    data_start = r + 1
    for idx, (month, sheet_name, inc_row, exp_row) in enumerate(monthly_refs):
        r += 1
        ws.row_dimensions[r].height = 20
        # 월 이름
        set_cell(ws, r, 1, f"{month:02d}월",
                 font=BOLD_FONT, fill=BALANCE_FILL,
                 alignment=CENTER, border=THIN_BORDER)
        # 수입 참조
        set_cell(ws, r, 2,
                 f"='{sheet_name}'!E{inc_row}",
                 font=NORMAL_FONT, fill=INCOME_FILL,
                 alignment=RIGHT, border=THIN_BORDER, number_format=KRW)
        # 지출 참조
        set_cell(ws, r, 3,
                 f"='{sheet_name}'!E{exp_row}",
                 font=NORMAL_FONT, fill=EXPENSE_FILL,
                 alignment=RIGHT, border=THIN_BORDER, number_format=KRW)
        # 잔액
        set_cell(ws, r, 4,
                 f"=B{r}-C{r}",
                 font=NORMAL_FONT, fill=SUMMARY_FILL,
                 alignment=RIGHT, border=THIN_BORDER, number_format=KRW)
        # 저축률
        set_cell(ws, r, 5,
                 f"=IF(B{r}=0,0,(B{r}-C{r})/B{r}*100)",
                 font=NORMAL_FONT, fill=BALANCE_FILL,
                 alignment=CENTER, border=THIN_BORDER,
                 number_format='0.0"%"')

    data_end = r

    # 연간 합계
    r += 1
    ws.row_dimensions[r].height = 26
    set_cell(ws, r, 1, "연간 합계",
             font=Font(name="맑은 고딕", bold=True, size=11),
             fill=SUMMARY_FILL, alignment=CENTER, border=MEDIUM_BORDER)
    for c, col in [(2, "B"), (3, "C"), (4, "D")]:
        set_cell(ws, r, c,
                 f"=SUM({col}{data_start}:{col}{data_end})",
                 font=Font(name="맑은 고딕", bold=True, size=11),
                 fill=SUMMARY_FILL, alignment=RIGHT,
                 border=MEDIUM_BORDER, number_format=KRW)
    set_cell(ws, r, 5,
             f"=IF(B{r}=0,0,(B{r}-C{r})/B{r}*100)",
             font=Font(name="맑은 고딕", bold=True, size=11),
             fill=SUMMARY_FILL, alignment=CENTER,
             border=MEDIUM_BORDER, number_format='0.0"%"')

    # ── 막대 차트 ─────────────────────────────────────────────
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = f"{year}년 월별 수입 vs 지출"
    chart.y_axis.title = "금액 (원)"
    chart.x_axis.title = "월"
    chart.style = 10
    chart.width = 22
    chart.height = 14

    data_ref = Reference(ws, min_col=2, max_col=3,
                         min_row=3, max_row=data_end)
    cats = Reference(ws, min_col=1, min_row=data_start, max_row=data_end)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, f"A{r+3}")

    return ws


# ══════════════════════════════════════════════════════════════
#  메인
# ══════════════════════════════════════════════════════════════
def main():
    year = datetime.date.today().year
    wb = openpyxl.Workbook()

    # 기본 시트 제거
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    monthly_refs = []

    # 12개월 시트 생성
    for month in range(1, 13):
        ws, inc_row, exp_row = create_monthly_sheet(wb, year, month)
        month_name = f"{year}년 {month:02d}월"
        monthly_refs.append((month, month_name, inc_row, exp_row))

    # 연간 요약 시트 (맨 앞에)
    create_summary_sheet(wb, year, monthly_refs)

    filename = f"가계부_{year}.xlsx"
    wb.save(filename)
    print(f"✅ '{filename}' 파일이 생성되었습니다!")
    print(f"   - 시트 구성: 연간요약 + 1월~12월 (총 13개 시트)")
    print(f"   - 수입/지출 항목별 카테고리 드롭다운 지원")
    print(f"   - 연간 수입·지출 비교 차트 포함")


if __name__ == "__main__":
    main()
