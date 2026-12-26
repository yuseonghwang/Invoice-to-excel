import datetime as dt
import os
import re
import zipfile

import pytest
from openpyxl import load_workbook

from invoice2excel import excel_report as X
from invoice2excel.core import ConversionError, ConversionResult, convert_files, default_output_path


def test_convert_all_samples(tmp_path, sample_paths):
    out = tmp_path / "거래명세서_정리_결과.xlsx"
    progress_calls = []
    result = convert_files(sample_paths, str(out), progress=lambda i, t, p: progress_calls.append((i, t, os.path.basename(p))))

    assert isinstance(result, ConversionResult)
    assert os.path.isfile(out)
    assert result.files_total == 6
    assert result.files_ok == 5
    assert result.files_failed == 1
    assert len(result.items) == 14
    assert result.error_count == 1
    assert result.warning_count == 0
    assert [c[0] for c in progress_calls] == [1, 2, 3, 4, 5, 6]
    assert all(c[1] == 6 for c in progress_calls)
    assert result.elapsed_sec >= 0

    # 날짜순 정렬
    dates = [it.date for it in result.items]
    assert dates == sorted(dates)
    assert dates[0] == dt.date(2026, 12, 1)
    assert dates[-1] == dt.date(2026, 12, 15)

    # 금액 합계
    assert sum(it.supply for it in result.items) == 267000
    assert sum(it.vat for it in result.items) == 26700
    assert sum(it.total for it in result.items) == 293700

    # 파일별 건수
    from collections import Counter

    counts = Counter(it.source_file for it in result.items)
    assert counts == {
        "sample_01_table.pdf": 3,
        "sample_02_lines.pdf": 3,
        "sample_03_receipt.pdf": 2,
        "sample_04_csv.csv": 4,
        "sample_05_text.txt": 2,
    }

    wb = load_workbook(str(out))
    assert wb.sheetnames == [X.SHEET_ALL, X.SHEET_SUMMARY, X.SHEET_ISSUES]
    ws = wb[X.SHEET_ALL]
    assert ws.max_row == 16
    # 전체내역 시트 셀 값이 result와 일치
    assert ws["C2"].value == "(주)미래상사" and ws["D2"].value == "A4 복사용지"
    assert ws["I15"].value == 5500  # 마지막 행: 카페라떼
    # 파싱 오류 시트는 스캔 PDF 1건
    assert wb[X.SHEET_ISSUES].max_row == 2
    assert wb[X.SHEET_ISSUES]["A2"].value == "sample_06_scanned.pdf"
    with zipfile.ZipFile(out) as zf:
        assert zf.testzip() is None


def test_summary_lines_text(tmp_path, sample_paths):
    res = convert_files(sample_paths, str(tmp_path / "s.xlsx"))
    text = "\n".join(res.summary_lines())
    assert "처리한 파일: 6개" in text
    assert "정리한 품목: 14건" in text
    assert "오류 1건" in text
    assert "주의 0건" in text
    assert "s.xlsx" in text


def test_convert_no_files_raises(tmp_path):
    with pytest.raises(ConversionError):
        convert_files([], str(tmp_path / "x.xlsx"))


def test_duplicate_paths_are_removed(tmp_path, valid_sample_paths):
    one = valid_sample_paths[0]
    res = convert_files([one, one, os.path.abspath(one)], str(tmp_path / "dup.xlsx"))
    assert res.files_total == 1
    assert len(res.items) == 3


def test_nonexistent_file_recorded_but_valid_files_still_convert(tmp_path, samples_dir):
    missing = str(tmp_path / "없는파일.pdf")
    valid = os.path.join(samples_dir, "sample_04_csv.csv")
    out = tmp_path / "mix.xlsx"
    res = convert_files([missing, valid], str(out))
    assert res.files_total == 2
    assert res.files_ok == 1 and res.files_failed == 1
    assert len(res.items) == 4
    assert res.error_count == 1
    assert os.path.isfile(out)
    wb = load_workbook(str(out))
    assert wb[X.SHEET_ISSUES]["A2"].value == "없는파일.pdf"


def test_only_unreadable_files_still_writes_workbook(tmp_path, samples_dir):
    out = tmp_path / "only_bad.xlsx"
    res = convert_files([os.path.join(samples_dir, "sample_06_scanned.pdf")], str(out))
    assert res.items == []
    assert res.error_count == 1
    assert res.files_failed == 1
    assert os.path.isfile(out)
    wb = load_workbook(str(out))
    assert wb[X.SHEET_ALL].max_row == 2
    assert "확인 필요 항목 없음" not in str(wb[X.SHEET_ISSUES]["A2"].value)


def test_output_directory_created(tmp_path, samples_dir):
    out = tmp_path / "새폴더" / "안쪽" / "결과.xlsx"
    res = convert_files([os.path.join(samples_dir, "sample_05_text.txt")], str(out))
    assert os.path.isfile(out)
    assert res.output_path == os.path.abspath(str(out))


def test_output_extension_and_default_path(tmp_path, samples_dir):
    first = os.path.join(samples_dir, "sample_01_table.pdf")
    default = default_output_path(first)
    assert os.path.dirname(default) == os.path.dirname(os.path.abspath(first))
    assert re.search(r"거래명세서_정리_\d{8}_\d{6}\.xlsx$", os.path.basename(default))

    plain = tmp_path / "결과물"
    res = convert_files([first], str(plain))
    # 확장자를 강제로 붙이지는 않고, 준 경로 그대로 저장한다
    assert os.path.isfile(str(plain))
    assert res.output_path == os.path.abspath(str(plain))


def test_relative_output_path(tmp_path, samples_dir, monkeypatch):
    monkeypatch.chdir(tmp_path)
    res = convert_files([os.path.join(samples_dir, "sample_04_csv.csv")], "상대경로_결과.xlsx")
    assert os.path.isfile(tmp_path / "상대경로_결과.xlsx")
    assert res.output_path == str(tmp_path / "상대경로_결과.xlsx")
