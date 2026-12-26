import datetime as dt
import os
import zipfile

import pytest
from openpyxl import load_workbook

from invoice2excel import excel_report as X
from invoice2excel.core import convert_files
from invoice2excel.parser import Issue, LineItem


@pytest.fixture(scope="module")
def full_workbook(tmp_path_factory, sample_paths):
    out = tmp_path_factory.mktemp("xlsx") / "전체결과.xlsx"
    result = convert_files(sample_paths, str(out))
    assert os.path.isfile(out)
    wb = load_workbook(str(out))
    return result, wb, str(out)


def test_sheet_names_and_order(full_workbook):
    _res, wb, _path = full_workbook
    assert wb.sheetnames == ["전체내역", "거래처별_요약", "파싱_오류_확인"]


def test_workbook_zip_integrity(full_workbook):
    _res, _wb, path = full_workbook
    with zipfile.ZipFile(path) as zf:
        assert zf.testzip() is None


def test_all_sheet_headers_and_sorting(full_workbook):
    _res, wb, _path = full_workbook
    ws = wb[X.SHEET_ALL]
    headers = [c.value for c in ws[1]]
    assert headers == X.ALL_HEADERS
    # 데이터 14건 (2~15행), 16행 합계
    assert ws.max_row == 16
    dates = [ws.cell(row=r, column=2).value for r in range(2, 16)]
    assert all(isinstance(d, dt.datetime) for d in dates)
    date_only = [d.date() for d in dates]
    assert date_only == sorted(date_only)
    assert date_only[0] == dt.date(2026, 12, 1)
    assert date_only[-1] == dt.date(2026, 12, 15)
    # No. 열은 1..14
    assert [ws.cell(row=r, column=1).value for r in range(2, 16)] == list(range(1, 15))
    # 같은 날짜(2026-12-08)는 출처 파일명 순 → 11~13행 sample_02_lines.pdf
    r11 = [ws.cell(row=r, column=10).value for r in range(11, 14)]
    assert r11 == ["sample_02_lines.pdf"] * 3


def test_all_sheet_totals_row_formulas(full_workbook):
    _res, wb, _path = full_workbook
    ws = wb[X.SHEET_ALL]
    assert ws["C16"].value == "합계"
    assert ws["D16"].value == "총 14건"
    assert ws["G16"].value == "=SUM(G2:G15)"
    assert ws["H16"].value == "=SUM(H2:H15)"
    assert ws["I16"].value == "=SUM(I2:I15)"
    # 합계 셀은 굵게
    assert ws["G16"].font.bold is True
    # 합계 행의 값으로 실제 합계를 교차 검증
    assert sum(ws.cell(row=r, column=7).value for r in range(2, 16)) == 267000
    assert sum(ws.cell(row=r, column=8).value for r in range(2, 16)) == 26700
    assert sum(ws.cell(row=r, column=9).value for r in range(2, 16)) == 293700


def test_all_sheet_formats_and_layout(full_workbook):
    _res, wb, _path = full_workbook
    ws = wb[X.SHEET_ALL]
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == "A1:K15"
    assert ws["B2"].number_format == "yyyy-mm-dd"
    assert ws["G2"].number_format == "#,##0.##"
    assert ws["I2"].number_format == "#,##0.##"
    assert ws["E2"].number_format == "#,##0.##"
    assert ws["G2"].alignment.horizontal == "right"
    assert ws["D2"].alignment.horizontal == "left"
    assert ws["B2"].alignment.horizontal == "center"
    # 숫자는 실제 숫자형
    assert isinstance(ws["G2"].value, (int, float))
    assert isinstance(ws["E2"].value, (int, float))
    # 머리글 서식
    assert ws["A1"].font.bold is True
    assert ws["A1"].fill.start_color.rgb.endswith("1F4E78")
    # 열 너비 자동 조정(모든 열에 값이 들어가고, 너무 넓지 않게 상한)
    for col in "ABCDEFGHIJK":
        assert ws.column_dimensions[col].width is not None
        assert 6 <= ws.column_dimensions[col].width <= 90
    assert ws.column_dimensions["B"].width >= 12
    assert ws.column_dimensions["C"].width >= 12
    assert ws.column_dimensions["K"].width >= 20


def test_summary_sheet_values_and_formulas(full_workbook):
    _res, wb, _path = full_workbook
    ws = wb[X.SHEET_SUMMARY]
    assert [c.value for c in ws[1]] == X.SUMMARY_HEADERS
    rows = [[ws.cell(row=r, column=c).value for c in range(1, 7)] for r in range(2, 7)]
    # 합계금액 내림차순
    assert [r[0] for r in rows] == ["별빛오피스", "대성전자상회", "(주)미래상사", "동백문구", "카페 온도"]
    by_vendor = {r[0]: r for r in rows}
    assert by_vendor["별빛오피스"][1:5] == [3, 79000, 7900, 86900]
    assert by_vendor["대성전자상회"][1:5] == [3, 74000, 7400, 81400]
    assert by_vendor["(주)미래상사"][1:5] == [3, 64000, 6400, 70400]
    assert by_vendor["동백문구"][1:5] == [2, 27000, 2700, 29700]
    assert by_vendor["카페 온도"][1:5] == [3, 23000, 2300, 25300]
    assert abs(sum(r[5] for r in rows) - 1.0) < 1e-9
    assert ws["F2"].number_format == "0.0%"
    assert ws["A7"].value == "합계"
    assert ws["B7"].value == "=SUM(B2:B6)"
    assert ws["C7"].value == "=SUM(C2:C6)"
    assert ws["E7"].value == "=SUM(E2:E6)"
    assert ws["F7"].value == "=SUM(F2:F6)"
    assert ws.freeze_panes == "A2"


def test_issues_sheet_rows(full_workbook):
    _res, wb, _path = full_workbook
    ws = wb[X.SHEET_ISSUES]
    assert [c.value for c in ws[1]] == X.ISSUE_HEADERS
    assert ws.max_row == 2
    row = [ws.cell(row=2, column=c).value for c in range(1, 5)]
    assert row[0] == "sample_06_scanned.pdf"
    assert row[1] == "오류"
    assert row[2] == "파일"
    assert "스캔" in row[3]
    assert ws["C2"].alignment.wrap_text is True
    assert "FDE8E8" in str(ws["D2"].fill.start_color.rgb)
    assert ws.column_dimensions["D"].width >= 60


def test_valid_only_workbook_has_no_issue_rows(tmp_path, valid_sample_paths):
    out = tmp_path / "ok.xlsx"
    res = convert_files(valid_sample_paths, str(out))
    assert res.error_count == 0 and res.warning_count == 0
    wb = load_workbook(str(out))
    ws = wb[X.SHEET_ISSUES]
    assert ws.max_row == 2
    assert "확인 필요 항목 없음" in ws["A2"].value
    assert "E6F4EA" in str(ws["A2"].fill.start_color.rgb)


def test_empty_workbook_does_not_crash(tmp_path):
    out = tmp_path / "empty.xlsx"
    X.write_report(str(out), [], [])
    wb = load_workbook(str(out))
    assert wb.sheetnames == ["전체내역", "거래처별_요약", "파싱_오류_확인"]
    assert "거래 내역이 없습니다" in wb[X.SHEET_ALL]["A2"].value
    assert "요약할 거래 내역이 없습니다" in wb[X.SHEET_SUMMARY]["A2"].value
    assert "확인 필요 항목 없음" in wb[X.SHEET_ISSUES]["A2"].value


def test_long_values_width_capped(tmp_path):
    long_name = "아주 긴 품목 이름 " * 10
    items = [
        LineItem(
            source_file="long.pdf",
            source_type="PDF",
            date=dt.date(2026, 1, 2),
            vendor="매우 긴 거래처 이름 " * 5,
            item=long_name,
            qty=1,
            unit_price=1000,
            supply=1000,
            vat=100,
            total=1100,
            note="비고 " * 30,
        )
    ]
    issues = [Issue("long.pdf", "주의", "품목 1", "메시지 " * 40)]
    out = tmp_path / "long.xlsx"
    X.write_report(str(out), items, issues)
    wb = load_workbook(str(out))
    ws = wb[X.SHEET_ALL]
    assert ws.column_dimensions["C"].width <= 34
    assert ws.column_dimensions["D"].width <= 40
    assert ws.column_dimensions["K"].width <= 34
    assert wb[X.SHEET_ISSUES]["D2"].value.startswith("메시지")


def test_unformatted_missing_values_are_blank(tmp_path):
    items = [LineItem(source_file="a.pdf", source_type="PDF", date=None, vendor="A", item="X", qty=None, unit_price=100, supply=100, vat=None, total=100)]
    out = tmp_path / "a.xlsx"
    X.write_report(str(out), items, [])
    wb = load_workbook(str(out))
    ws = wb[X.SHEET_ALL]
    assert ws["B2"].value is None
    assert ws["E2"].value is None
    assert ws["H2"].value is None
    assert ws["G2"].value == 100
    # 합계 수식은 그대로 들어감
    assert ws["G3"].value == "=SUM(G2:G2)"
