import os
import subprocess
import sys

from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MAIN = os.path.join(ROOT, "main.py")


def run_cli(*args, cwd=None):
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    return subprocess.run(
        [sys.executable, MAIN, *args],
        cwd=cwd or ROOT,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )


def test_help_lists_cli_option():
    proc = run_cli("--help")
    assert proc.returncode == 0
    assert "--cli" in proc.stdout
    assert "--output" in proc.stdout
    assert "--version" in proc.stdout


def test_version():
    proc = run_cli("--version")
    assert proc.returncode == 0
    assert "1.0.0" in proc.stdout


def test_cli_without_files_returns_2():
    proc = run_cli("--cli")
    assert proc.returncode == 2
    assert "파일 경로가 필요합니다" in proc.stderr


def test_cli_converts_all_samples(tmp_path, sample_paths):
    out = tmp_path / "CLI결과.xlsx"
    proc = run_cli("--cli", *sample_paths, "-o", str(out))
    assert proc.returncode == 0, proc.stderr + proc.stdout
    assert "정리한 품목: 14건" in proc.stdout
    assert "처리한 파일: 6개 (정상 5개, 문제 1개)" in proc.stdout
    assert "sample_06_scanned.pdf" in proc.stdout
    assert "[6/6] sample_06_scanned.pdf" in proc.stdout
    assert os.path.isfile(out)
    wb = load_workbook(str(out))
    assert wb.sheetnames == ["전체내역", "거래처별_요약", "파싱_오류_확인"]
    assert wb["전체내역"]["D2"].value == "A4 복사용지"


def test_cli_quiet_hides_progress(tmp_path, valid_sample_paths):
    out = tmp_path / "quiet.xlsx"
    proc = run_cli("--cli", "--quiet", *valid_sample_paths, "-o", str(out))
    assert proc.returncode == 0
    assert "[1/" not in proc.stdout
    assert "정리한 품목: 14건" in proc.stdout


def test_cli_files_as_positional_without_flag(tmp_path, samples_dir):
    out = tmp_path / "auto_cli.xlsx"
    proc = run_cli(os.path.join(samples_dir, "sample_04_csv.csv"), "-o", str(out))
    assert proc.returncode == 0
    assert os.path.isfile(out)
    assert "정리한 품목: 4건" in proc.stdout


def test_cli_only_scanned_returns_3(tmp_path, samples_dir):
    out = tmp_path / "scan.xlsx"
    proc = run_cli("--cli", os.path.join(samples_dir, "sample_06_scanned.pdf"), "-o", str(out))
    assert proc.returncode == 3
    assert "정리한 품목: 0건" in proc.stdout
    assert os.path.isfile(out)


def test_cli_default_output_path(tmp_path, samples_dir):
    sample = os.path.join(samples_dir, "sample_05_text.txt")
    proc = run_cli("--cli", sample)
    assert proc.returncode == 0
    # 기본 저장 위치는 첫 파일과 같은 폴더
    files = [f for f in os.listdir(samples_dir) if f.startswith("거래명세서_정리_") and f.endswith(".xlsx")]
    for f in files:
        try:
            os.remove(os.path.join(samples_dir, f))
        except OSError:
            pass
    assert len(files) >= 1
    assert "완료:" in proc.stdout


def test_cli_missing_file_is_reported(tmp_path):
    out = tmp_path / "missing.xlsx"
    proc = run_cli("--cli", str(tmp_path / "없음.pdf"), "-o", str(out))
    assert proc.returncode == 3
    assert "파일을 찾을 수 없습니다" in proc.stdout
    assert os.path.isfile(out)


def test_cli_unwritable_output_returns_1(tmp_path, samples_dir):
    # 폴더가 아닌 파일 아래에 저장하려 하면 실패해야 한다
    blocker = tmp_path / "blocker"
    blocker.write_text("x", encoding="utf-8")
    proc = run_cli("--cli", os.path.join(samples_dir, "sample_04_csv.csv"), "-o", str(blocker / "out.xlsx"))
    assert proc.returncode == 1
    assert "오류" in proc.stderr
