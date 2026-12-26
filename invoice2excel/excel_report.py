"""파싱한 거래 내역을 세 개 시트의 엑셀(.xlsx) 리포트로 만든다.

시트 구성
    1) 전체내역        - 파일·날짜순 정렬된 품목 표 + 합계 행(수식)
    2) 거래처별_요약   - 거래처별 건수·공급가액·부가세·합계금액·비중
    3) 파싱_오류_확인  - 읽지 못한 파일, 누락된 값, 금액 불일치 경고
"""
from __future__ import annotations

import datetime as dt
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SHEET_ALL = "전체내역"
SHEET_SUMMARY = "거래처별_요약"
SHEET_ISSUES = "파싱_오류_확인"

ALL_HEADERS = ["No.", "날짜", "거래처", "품목", "수량", "단가", "공급가액", "부가세", "합계금액", "출처파일", "비고"]
ALL_WIDTHS_OVERRIDE = {"A": 6, "B": 12, "E": 9, "F": 12, "G": 13, "H": 12, "I": 13, "J": 30, "K": 34}
SUMMARY_HEADERS = ["거래처", "건수", "공급가액", "부가세", "합계금액", "비중"]
ISSUE_HEADERS = ["파일명", "구분", "위치", "내용"]

FONT_NAME = "맑은 고딕"
HEADER_FONT = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name=FONT_NAME, size=10, color="1F1F1F")
BOLD_FONT = Font(name=FONT_NAME, size=10, bold=True, color="1F1F1F")
NOTE_FONT = Font(name=FONT_NAME, size=10, italic=True, color="6B7280")
ERROR_FONT = Font(name=FONT_NAME, size=10, bold=True, color="9C0006")
WARN_FONT = Font(name=FONT_NAME, size=10, color="8A5A00")
OK_FONT = Font(name=FONT_NAME, size=10, color="1E6B3A")

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUMMARY_HEADER_FILL = PatternFill("solid", fgColor="2E6B3E")
ISSUE_HEADER_FILL = PatternFill("solid", fgColor="8C2F2F")
ZEBRA_FILL = PatternFill("solid", fgColor="F2F7FB")
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
ERROR_FILL = PatternFill("solid", fgColor="FDE8E8")
WARN_FILL = PatternFill("solid", fgColor="FFF7E0")
OK_FILL = PatternFill("solid", fgColor="E6F4EA")
NOTE_FILL = PatternFill("solid", fgColor="FFF9E6")

THIN = Side(style="thin", color="D0D7DE")
MEDIUM = Side(style="medium", color="1F4E78")
DOUBLE = Side(style="double", color="1F4E78")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_HEADER = Border(left=THIN, right=THIN, top=MEDIUM, bottom=MEDIUM)
BORDER_TOTAL = Border(left=THIN, right=THIN, top=DOUBLE, bottom=DOUBLE)

DATE_FMT = "yyyy-mm-dd"
MONEY_FMT = "#,##0.##"
QTY_FMT = "#,##0.##"
PCT_FMT = "0.0%"

ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)


def _display_width(text) -> int:
    s = "" if text is None else str(text)
    width = 0
    for ch in s:
        # 한글·전각 문자는 2칸으로 계산
        width += 2 if ord(ch) > 0x2E7F else 1
    return width


def _num_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (int, float)) and float(v).is_integer():
        return f"{int(v):,}"
    return f"{v:,}"


def _set_widths(ws, widths: dict[str, int]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[col].width = max(6, min(w, 90))


def _style_header(ws, row: int, n_cols: int, fill: PatternFill) -> None:
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = fill
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_HEADER
    ws.row_dimensions[row].height = 24


def _write_all_sheet(wb: Workbook, items: list) -> None:
    ws = wb.active
    ws.title = SHEET_ALL
    ws.sheet_properties.tabColor = "1F4E78"

    for c, h in enumerate(ALL_HEADERS, 1):
        ws.cell(row=1, column=c, value=h)
    _style_header(ws, 1, len(ALL_HEADERS), HEADER_FILL)

    n = len(items)
    if n == 0:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(ALL_HEADERS))
        cell = ws.cell(row=2, column=1, value="정리된 거래 내역이 없습니다. '파싱_오류_확인' 시트를 확인해 주세요.")
        cell.font = WARN_FONT
        cell.fill = NOTE_FILL
        cell.alignment = ALIGN_LEFT
        ws.freeze_panes = "A2"
        _set_widths(ws, ALL_WIDTHS_OVERRIDE)
        return

    for i, it in enumerate(items, 1):
        r = i + 1
        values = [i, it.date, it.vendor, it.item, it.qty, it.unit_price, it.supply, it.vat, it.total, it.source_file, it.note]
        for c, v in enumerate(values, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER_ALL
            if i % 2 == 0:
                cell.fill = ZEBRA_FILL
            if c == 1:
                cell.alignment = ALIGN_CENTER
            elif c == 2:
                if isinstance(v, dt.datetime):
                    v = v.date()
                if isinstance(v, dt.date):
                    cell.number_format = DATE_FMT
                cell.alignment = ALIGN_CENTER
            elif c in (3, 4, 10, 11):
                cell.alignment = ALIGN_WRAP if c == 11 else ALIGN_LEFT
            else:
                cell.alignment = ALIGN_RIGHT
                if c == 5:
                    cell.number_format = QTY_FMT
                elif c in (6, 7, 8, 9) and isinstance(v, (int, float)):
                    cell.number_format = MONEY_FMT

    total_row = n + 2
    first_data, last_data = 2, n + 1
    ws.cell(row=total_row, column=3, value="합계")
    ws.cell(row=total_row, column=4, value=f"총 {n}건")
    for col_letter in ("G", "H", "I"):
        ws[f"{col_letter}{total_row}"] = f"=SUM({col_letter}{first_data}:{col_letter}{last_data})"
    for c in range(1, len(ALL_HEADERS) + 1):
        cell = ws.cell(row=total_row, column=c)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = BORDER_TOTAL
        cell.alignment = ALIGN_LEFT if c in (3, 4) else ALIGN_RIGHT
        if c in (7, 8, 9):
            cell.number_format = MONEY_FMT
    ws.row_dimensions[total_row].height = 22

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(ALL_HEADERS))}{last_data}"

    # 열 너비 자동 조정
    widths: dict[str, int] = {}
    for c in range(1, len(ALL_HEADERS) + 1):
        letter = get_column_letter(c)
        best = _display_width(ALL_HEADERS[c - 1]) + 2
        if letter in ALL_WIDTHS_OVERRIDE:
            best = max(best, ALL_WIDTHS_OVERRIDE[letter])
        if letter == "A":
            best = 6
        elif letter == "B":
            best = 12
        elif letter in ("C", "D"):
            for it in items:
                best = max(best, _display_width(getattr(it, "vendor" if letter == "C" else "item", "")) + 2)
            best = min(max(best, 10), 34 if letter == "C" else 40)
        elif letter == "E":
            best = 9
        elif letter in ("F", "G", "H", "I"):
            for it in items:
                v = {"F": it.unit_price, "G": it.supply, "H": it.vat, "I": it.total}[letter]
                best = max(best, _display_width(_num_text(v)) + 2)
            best = max(best, 10)
        elif letter == "J":
            best = 30
        elif letter == "K":
            best = 34
        widths[letter] = best
    _set_widths(ws, widths)

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"


def _write_summary_sheet(wb: Workbook, items: list) -> None:
    ws = wb.create_sheet(SHEET_SUMMARY)
    ws.sheet_properties.tabColor = "2E6B3E"
    for c, h in enumerate(SUMMARY_HEADERS, 1):
        ws.cell(row=1, column=c, value=h)
    _style_header(ws, 1, len(SUMMARY_HEADERS), SUMMARY_HEADER_FILL)

    agg: dict[str, dict] = defaultdict(lambda: {"count": 0, "supply": 0, "vat": 0, "total": 0})
    for it in items:
        key = it.vendor or "(거래처 미확인)"
        agg[key]["count"] += 1
        agg[key]["supply"] += it.supply or 0
        agg[key]["vat"] += it.vat or 0
        agg[key]["total"] += it.total or 0

    grand_total = sum(v["total"] for v in agg.values())
    rows = sorted(agg.items(), key=lambda kv: (-kv[1]["total"], kv[0]))

    if not rows:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(SUMMARY_HEADERS))
        cell = ws.cell(row=2, column=1, value="요약할 거래 내역이 없습니다.")
        cell.font = WARN_FONT
        cell.fill = NOTE_FILL
        cell.alignment = ALIGN_LEFT
        ws.freeze_panes = "A2"
        _set_widths(ws, {"A": 24, "B": 8, "C": 14, "D": 13, "E": 14, "F": 10})
        return

    def _clean_total(v):
        v = round(v, 4)
        return int(v) if float(v).is_integer() else v

    widths = {"A": max(20, max(_display_width(r[0]) for r in rows) + 2), "B": 8, "C": 14, "D": 13, "E": 14, "F": 10}
    for i, (vendor, v) in enumerate(rows, 1):
        r = i + 1
        ratio = (v["total"] / grand_total) if grand_total else 0
        values = [vendor, v["count"], _clean_total(v["supply"]), _clean_total(v["vat"]), _clean_total(v["total"]), ratio]
        for c, val in enumerate(values, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.font = BODY_FONT
            cell.border = BORDER_ALL
            if i % 2 == 0:
                cell.fill = ZEBRA_FILL
            if c == 1:
                cell.alignment = ALIGN_LEFT
            elif c == 2:
                cell.alignment = ALIGN_CENTER
            elif c == 6:
                cell.alignment = ALIGN_RIGHT
                cell.number_format = PCT_FMT
            else:
                cell.alignment = ALIGN_RIGHT
                cell.number_format = MONEY_FMT

    total_row = len(rows) + 2
    last = len(rows) + 1
    ws.cell(row=total_row, column=1, value="합계")
    for col_letter in ("B", "C", "D", "E", "F"):
        ws[f"{col_letter}{total_row}"] = f"=SUM({col_letter}2:{col_letter}{last})"
    for c in range(1, len(SUMMARY_HEADERS) + 1):
        cell = ws.cell(row=total_row, column=c)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = BORDER_TOTAL
        cell.alignment = ALIGN_LEFT if c == 1 else (ALIGN_CENTER if c == 2 else ALIGN_RIGHT)
        if c in (3, 4, 5):
            cell.number_format = MONEY_FMT
        elif c == 6:
            cell.number_format = PCT_FMT
    ws.row_dimensions[total_row].height = 22

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(SUMMARY_HEADERS))}{last}"
    _set_widths(ws, widths)
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _write_issues_sheet(wb: Workbook, issues: list) -> None:
    ws = wb.create_sheet(SHEET_ISSUES)
    ws.sheet_properties.tabColor = "C62828"
    for c, h in enumerate(ISSUE_HEADERS, 1):
        ws.cell(row=1, column=c, value=h)
    _style_header(ws, 1, len(ISSUE_HEADERS), ISSUE_HEADER_FILL)

    if not issues:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(ISSUE_HEADERS))
        cell = ws.cell(row=2, column=1, value="확인 필요 항목 없음 — 모든 파일이 정상적으로 정리되었습니다.")
        cell.font = OK_FONT
        cell.fill = OK_FILL
        cell.alignment = ALIGN_LEFT
        ws.row_dimensions[2].height = 22
    else:
        # 오류를 먼저, 그다음 주의. 같은 구분 안에서는 들어온 순서 유지
        ordered = sorted(enumerate(issues), key=lambda pair: (0 if pair[1].level == "오류" else 1, pair[0]))
        for i, (_orig, issue) in enumerate(ordered, 1):
            r = i + 1
            values = [issue.source_file, issue.level, issue.location, issue.message]
            is_error = issue.level == "오류"
            for c, val in enumerate(values, 1):
                cell = ws.cell(row=r, column=c, value=val)
                cell.font = ERROR_FONT if is_error else WARN_FONT
                cell.fill = ERROR_FILL if is_error else WARN_FILL
                cell.border = BORDER_ALL
                cell.alignment = ALIGN_CENTER if c == 2 else (ALIGN_WRAP if c in (1, 3, 4) else ALIGN_LEFT)
            # 긴 내용은 줄바꿈에 맞춰 행 높이를 늘린다
            est_lines = max(1, (_display_width(issue.message) // 78) + 1)
            ws.row_dimensions[r].height = max(18, 15 * est_lines)

    ws.freeze_panes = "A2"
    _set_widths(ws, {"A": 28, "B": 8, "C": 22, "D": 84})
    ws.auto_filter.ref = f"A1:D{max(1, len(issues) + 1)}"


def write_report(output_path: str, items: list, issues: list) -> str:
    """items(정렬 완료)와 issues로 xlsx 파일을 쓰고 경로를 돌려준다."""
    wb = Workbook()
    wb.properties.creator = "InvoiceToExcel"
    wb.properties.lastModifiedBy = "InvoiceToExcel"
    wb.properties.title = "거래명세서 정리 결과"
    wb.properties.description = "거래명세서·영수증 PDF/CSV/TXT에서 추출한 내역"
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass

    _write_all_sheet(wb, items)
    _write_summary_sheet(wb, items)
    _write_issues_sheet(wb, issues)

    wb.active = 0
    wb.save(output_path)
    return output_path
