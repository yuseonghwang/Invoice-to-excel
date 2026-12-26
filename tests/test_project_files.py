import os
import re

import pytest

TEXT_EXTS = {".py", ".md", ".txt", ".bat", ".csv", ".ini", ".spec", ".toml", ".cfg", ".json", ".yml", ".yaml", ".html", ".css", ".js"}
SKIP_DIRS = {"__pycache__", ".pytest_cache", ".git", ".mypy_cache"}

# 사용자 이름·브랜드가 결과물 어디에도 들어가면 안 된다.
# (이 테스트 파일 자체가 검사에 걸리지 않도록 조각을 합쳐 만든다)
FORBIDDEN_TOKENS = [
    "황" + "유" + "성",
    "유" + "성",
    "유" + "성" + "랩",
    "Yuse" + "ongLab",
    "yuse" + "onglab",
    "yuse" + "ong",
]


def _iter_text_files(root: str):
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS and not d.startswith(".")]
        for fn in filenames:
            ext = os.path.splitext(fn)[1].lower()
            if ext in TEXT_EXTS:
                yield os.path.join(dirpath, fn)


def test_no_forbidden_name_or_brand_anywhere(root_dir):
    hits = []
    for path in _iter_text_files(root_dir):
        try:
            content = open(path, "r", encoding="utf-8", errors="ignore").read()
        except OSError:
            continue
        low = content.lower()
        for token in FORBIDDEN_TOKENS:
            if token.lower() in low:
                hits.append((os.path.relpath(path, root_dir), token))
    assert hits == [], f"이름·브랜드 문자열이 남아 있습니다: {hits}"


def test_build_exe_bat_is_pure_ascii_and_crlf(root_dir):
    path = os.path.join(root_dir, "build_exe.bat")
    assert os.path.isfile(path)
    data = open(path, "rb").read()
    # 1) 순수 ASCII (한글 echo 깨짐 방지)
    assert all(b < 128 for b in data), "build_exe.bat에 ASCII가 아닌 바이트가 있습니다"
    # 2) 모든 줄이 CRLF
    assert data.count(b"\r\n") > 5
    assert data.count(b"\n") == data.count(b"\r\n")
    assert data.count(b"\r") == data.count(b"\r\n")
    text = data.decode("ascii").lower()
    assert "@echo off" in text
    assert "pyinstaller" in text
    assert "--onefile" in text
    assert "--windowed" in text
    assert "main.py" in text
    assert "requirements.txt" in text
    assert "invoicetoexcel" in text
    assert "pip install" in text
    assert "pause" in text
    # 실패 시 errorlevel 검사
    assert text.count("if errorlevel 1") >= 3


def test_requirements(root_dir):
    req = open(os.path.join(root_dir, "requirements.txt"), encoding="utf-8").read()
    assert "pdfplumber" in req
    assert "openpyxl" in req
    assert "PySide" not in req  # tkinter 표준 라이브러리만 사용
    assert "playwright" not in req and "requests" not in req  # 외부 API/서버 없음


def test_readme_covers_features_and_limits(root_dir):
    readme = open(os.path.join(root_dir, "README.md"), encoding="utf-8").read()
    for keyword in [
        "전체내역",
        "거래처별_요약",
        "파싱_오류_확인",
        "pdfplumber",
        "openpyxl",
        "tkinter",
        "build_exe.bat",
        "python main.py",
        "--cli",
        "스캔",
        "OCR",
        "로컬",
        "무료",
    ]:
        assert keyword in readme, f"README에 '{keyword}' 안내가 없습니다"
    assert len(readme) > 1500
    # 과장 금지: 스캔 이미지 PDF는 읽지 못한다고 분명히 안내
    assert "읽을 수 없" in readme or "읽지 못" in readme


def test_promo_drafts_exist(root_dir):
    kmong_path = os.path.join(root_dir, "promo", "kmong_draft.md")
    tistory_path = os.path.join(root_dir, "promo", "tistory_draft.md")
    assert os.path.isfile(kmong_path), "promo/kmong_draft.md가 없습니다"
    assert os.path.isfile(tistory_path), "promo/tistory_draft.md가 없습니다"

    kmong = open(kmong_path, encoding="utf-8").read()
    assert len(kmong) > 1500
    for token in ["5,000", "10,000", "15,000", "STANDARD", "DELUXE", "PREMIUM", "1:1", ".exe", "스캔"]:
        assert token in kmong, f"kmong 초안에 '{token}'이(가) 없습니다"

    tistory = open(tistory_path, encoding="utf-8").read()
    assert len(tistory) > 800
    for token in ["거래명세서", "엑셀", "다운로드", "스캔"]:
        assert token in tistory, f"tistory 초안에 '{token}'이(가) 없습니다"


def test_main_entry_points(root_dir):
    main = open(os.path.join(root_dir, "main.py"), encoding="utf-8").read()
    assert "--cli" in main
    assert "run_gui" in main
    assert "convert_files" in main
    assert "invoice2excel" in main


def test_license_and_package_metadata(root_dir):
    lic = open(os.path.join(root_dir, "LICENSE"), encoding="utf-8").read()
    assert "MIT License" in lic
    init = open(os.path.join(root_dir, "invoice2excel", "__init__.py"), encoding="utf-8").read()
    assert "__version__" in init
    assert "1.0.0" in init


def test_no_network_or_ocr_imports_in_package(root_dir):
    pattern = re.compile(r"^\s*(?:import|from)\s+(requests|httpx|urllib\.request|socket|playwright|pytesseract|easyocr|openai|anthropic)\b", re.M)
    for path in _iter_text_files(os.path.join(root_dir, "invoice2excel")):
        if not path.endswith(".py"):
            continue
        src = open(path, encoding="utf-8").read()
        assert not pattern.search(src), f"{os.path.basename(path)}에 네트워크/OCR/유료 API import가 있습니다"
