import argparse
import os
import re
import subprocess
import sys

import pytest

from invoice2excel import gui
from invoice2excel.core import convert_files


def test_gui_module_imports_without_display():
    # tkinter가 없는 환경에서도 모듈은 문제없이 import 되어야 한다
    assert isinstance(gui.TK_AVAILABLE, bool)
    assert callable(gui.run_gui)


def test_run_gui_without_tkinter_returns_friendly_error(capsys):
    if gui.TK_AVAILABLE:
        pytest.skip("이 환경에는 tkinter가 있어 화면 없이 run_gui를 시험할 수 없습니다")
    code = gui.run_gui()
    captured = capsys.readouterr()
    assert code == 1
    assert "tkinter" in captured.err
    assert "--cli" in captured.err


@pytest.mark.parametrize(
    "size,expected",
    [
        (0, "0 B"),
        (512, "512 B"),
        (1024, "1.0 KB"),
        (1536, "1.5 KB"),
        (1048576, "1.0 MB"),
        (5 * 1024 * 1024, "5.0 MB"),
        (3 * 1024**3, "3.0 GB"),
    ],
)
def test_human_size(size, expected):
    assert gui.human_size(size) == expected


@pytest.mark.parametrize(
    "path,expected",
    [
        ("결과", "결과.xlsx"),
        ("결과.xlsx", "결과.xlsx"),
        ("결과.XLSX", "결과.XLSX"),
        ("a.b/c", "a.b/c.xlsx"),
        ("", ""),
    ],
)
def test_ensure_xlsx_extension(path, expected):
    assert gui.ensure_xlsx_extension(path) == expected


def test_suggest_output_name_pattern():
    name = gui.suggest_output_name()
    assert re.fullmatch(r"거래명세서_정리_\d{8}_\d{6}\.xlsx", name)


def test_list_sample_files_includes_six(samples_dir):
    files = gui.list_sample_files()
    assert len(files) == 6
    assert all(os.path.isfile(f) for f in files)
    exts = {os.path.splitext(f)[1] for f in files}
    assert exts == {".pdf", ".csv", ".txt"}


def test_build_result_text_contains_summary_and_errors(tmp_path, sample_paths):
    res = convert_files(sample_paths, str(tmp_path / "gui_result.xlsx"))
    text = gui.build_result_text(res)
    assert "정리 완료" in text
    assert "정리한 품목: 14건" in text
    assert "읽지 못한 파일" in text
    assert "sample_06_scanned.pdf" in text
    assert "스캔" in text
    assert "파일별 품목 수" in text
    assert str(tmp_path / "gui_result.xlsx") in text


def test_gui_source_has_one_hand_shortcuts_and_threaded_work(root_dir):
    src = open(os.path.join(root_dir, "invoice2excel", "gui.py"), encoding="utf-8").read()
    # 키보드 단축키
    assert "Control-o" in src
    assert "<F5>" in src
    assert "<Delete>" in src
    # 큰 실행 버튼과 진행 표시
    assert 'text="▶  엑셀로 정리하기  (F5)"' in src
    assert "Progressbar" in src
    # 화면이 멈추지 않게 별도 스레드
    assert "threading.Thread" in src
    # 스캔 PDF 한계 안내
    assert "스캔 이미지 PDF는 읽지 못합니다" in src
    # tkinter import는 try/except 안에서
    assert "TK_AVAILABLE = False" in src


def test_gui_build_result_text_handles_warnings(tmp_path, samples_dir):
    # 주의(warning)가 있는 파일을 하나 만들어 문구가 나오는지 확인
    p = tmp_path / "warning.txt"
    p.write_text("거래처: 테스트\n날짜: 2026-12-01\nA4용지   2   1,000   5,000   500   5,500\n", encoding="utf-8")
    res = convert_files([str(p)], str(tmp_path / "w.xlsx"))
    text = gui.build_result_text(res)
    assert "주의 1건" in text
    assert "수량×단가" in text


def test_main_without_args_opens_gui_or_reports_cleanly():
    if gui.TK_AVAILABLE:
        pytest.skip("tkinter가 있으면 GUI가 열리므로 서브프로세스 테스트를 건너뜁니다")
    main_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "main.py")
    proc = subprocess.run([sys.executable, main_path], capture_output=True, text=True, timeout=30)
    assert proc.returncode == 1
    assert "tkinter" in proc.stderr
    assert "--cli" in proc.stderr


def test_cli_parser_is_gui_free():
    # argparse 옵션 검증은 gui 모듈 없이 동작
    import main

    parser = main.build_parser()
    args = parser.parse_args(["--cli", "a.pdf", "-o", "b.xlsx"])
    assert isinstance(args, argparse.Namespace)
    assert args.cli and args.files == ["a.pdf"] and args.output == "b.xlsx"
