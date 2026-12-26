#!/usr/bin/env python3
"""테스트용 샘플 거래명세서 파일을 만든다 (samples/ 폴더).

- sample_01_table.pdf    : 칸이 그어진 표(grid) 형식
- sample_02_lines.pdf    : 표 없이 '날짜  품목  수량  단가  공급가액  부가세  합계금액' 줄 형식
- sample_03_receipt.pdf  : '품목: / 수량: / 단가: ...' 키-값 블록 영수증 형식
- sample_04_csv.csv      : 열 이름이 있는 CSV
- sample_05_text.txt     : 거래처가 여러 곳인 자유 텍스트
- sample_06_scanned.pdf  : 글자 없이 이미지로만 된 스캔 PDF (읽지 못하는 예시)

필요한 라이브러리: reportlab, Pillow (샘플을 다시 만들 때만 필요)
한글 폰트는 아래 후보 중 처음 찾은 파일을 쓴다.
"""
from __future__ import annotations

import os
import sys

from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from reportlab.lib import colors

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.abspath(os.path.join(HERE, "..", "samples"))

FONT_CANDIDATES = [
    os.environ.get("INVOICE_SAMPLE_FONT", ""),
    "/usr/share/fonts/pickle-hwp/NotoSansCJKkr-Regular.ttf",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "C:/Windows/Fonts/malgun.ttf",
    "C:/Windows/Fonts/gulim.ttc",
    "/System/Library/Fonts/AppleSDGothicNeo.ttc",
]


def register_korean_font() -> str:
    for path in FONT_CANDIDATES:
        if path and os.path.isfile(path):
            try:
                if path.lower().endswith(".ttc"):
                    pdfmetrics.registerFont(TTFont("SampleKR", path, subfontIndex=0))
                else:
                    pdfmetrics.registerFont(TTFont("SampleKR", path))
                return path
            except Exception:
                continue
    raise RuntimeError("한글 폰트를 찾지 못했습니다. 환경변수 INVOICE_SAMPLE_FONT에 TTF 경로를 지정해 주세요.")


def _ps(name: str, size: float = 10, leading: float | None = None, bold: bool = False):
    return ParagraphStyle(
        name,
        fontName="SampleKR",
        fontSize=size,
        leading=leading or (size * 1.45),
        textColor=colors.HexColor("#1F1F1F"),
    )


def make_table_pdf(path: str) -> None:
    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=15 * mm, bottomMargin=15 * mm)
    story = []
    story.append(Paragraph("거래명세서", _ps("title", 20, 26)))
    story.append(Spacer(1, 6))
    story.append(Paragraph("공급자: 한빛문구  사업자등록번호: 123-45-67890", _ps("info", 9.5)))
    story.append(Paragraph("거래처: (주)미래상사", _ps("info2", 10.5)))
    story.append(Paragraph("작성일자: 2026-12-01", _ps("info3", 10.5)))
    story.append(Spacer(1, 12))

    data = [
        ["품목", "수량", "단가", "공급가액", "부가세", "합계금액"],
        ["A4 복사용지", "10", "3,500", "35,000", "3,500", "38,500"],
        ["볼펜(검정)", "20", "800", "16,000", "1,600", "17,600"],
        ["스테이플러", "2", "6,500", "13,000", "1,300", "14,300"],
        ["합계", "", "", "64,000", "6,400", "70,400"],
    ]
    table = Table(data, colWidths=[150, 46, 66, 84, 72, 88], rowHeights=[24, 22, 22, 22, 22])
    style = [
        ("FONTNAME", (0, 0), (-1, -1), "SampleKR"),
        ("FONTSIZE", (0, 0), (-1, -1), 9.5),
        ("GRID", (0, 0), (-1, -1), 0.8, colors.HexColor("#333333")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E8EEF5")),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#FFF2CC")),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]
    table.setStyle(TableStyle(style))
    story.append(table)
    story.append(Spacer(1, 10))
    story.append(Paragraph("위와 같이 거래 내역을 정리합니다.", _ps("foot", 9)))
    doc.build(story)


def make_lines_pdf(path: str) -> None:
    c = canvas.Canvas(path, pagesize=A4)
    width, height = A4
    c.setFont("SampleKR", 18)
    c.drawString(36, height - 50, "거래명세서 (텍스트형)")
    c.setFont("SampleKR", 10.5)
    c.drawString(36, height - 78, "거래처: 대성전자상회")
    c.drawString(36, height - 94, "작성일자: 2026-12-08")
    c.setFont("SampleKR", 9)
    c.drawString(36, height - 112, "아래 품목별 내역을 확인해 주세요.")

    xs = [36, 100, 290, 335, 405, 470, 535]
    rows = [
        ["2026-12-08", "무선 마우스", "3", "12,000", "36,000", "3,600", "39,600"],
        ["2026-12-08", "USB-C 케이블 1m", "5", "4,000", "20,000", "2,000", "22,000"],
        ["2026-12-08", "모니터 받침대", "1", "18,000", "18,000", "1,800", "19,800"],
    ]
    y = height - 150
    c.setFont("SampleKR", 10)
    for row in rows:
        for x, val in zip(xs, row):
            c.drawString(x, y, val)
        y -= 22
    c.setFont("SampleKR", 10.5)
    c.drawString(405, y - 26, "총 합계금액: 81,400")
    c.showPage()
    c.save()


def make_receipt_pdf(path: str) -> None:
    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm, topMargin=18 * mm, bottomMargin=18 * mm)
    s = _ps("line", 11)
    story = [
        Paragraph("영수증", _ps("title", 20, 26)),
        Spacer(1, 8),
        Paragraph("가맹점: 카페 온도", s),
        Paragraph("거래일자: 2026-12-15", s),
        Spacer(1, 16),
        Paragraph("품목: 아메리카노", s),
        Paragraph("수량: 2", s),
        Paragraph("단가: 4,500", s),
        Paragraph("공급가액: 9,000", s),
        Paragraph("부가세: 900", s),
        Paragraph("합계금액: 9,900", s),
        Spacer(1, 18),
        Paragraph("품목: 카페라떼", s),
        Paragraph("수량: 1", s),
        Paragraph("단가: 5,000", s),
        Paragraph("공급가액: 5,000", s),
        Paragraph("부가세: 500", s),
        Paragraph("합계금액: 5,500", s),
        Spacer(1, 20),
        Paragraph("총 합계금액: 15,400", _ps("total", 12)),
        Paragraph("결제수단: 카드", _ps("pay", 10)),
    ]
    doc.build(story)


def make_csv(path: str) -> None:
    text = (
        "날짜,거래처,품목,수량,단가,공급가액,부가세,합계금액\r\n"
        "2026-12-02,별빛오피스,모니터 받침대,2,13000,26000,2600,28600\r\n"
        "2026-12-04,별빛오피스,노트북 거치대,1,32000,32000,3200,35200\r\n"
        "2026-12-05,동백문구,형광펜 세트,4,2500,10000,1000,11000\r\n"
        "2026-12-06,카페 온도,아메리카노,2,4500,9000,900,9900\r\n"
    )
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        f.write(text)


def make_txt(path: str) -> None:
    text = (
        "[거래 내역 메모 - 12월 1주차]\n"
        "\n"
        "거래처: 별빛오피스\n"
        "날짜: 2026-12-03\n"
        "\n"
        "HDMI 케이블   3   7,000   21,000   2,100   23,100\n"
        "\n"
        "거래처: 동백문구\n"
        "날짜: 2026-12-07\n"
        "\n"
        "파일 정리함   2   8,500   17,000   1,700   18,700\n"
    )
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)


def make_scanned_pdf(path: str, font_path: str) -> None:
    """글자 정보가 전혀 없는(이미지만 있는) PDF."""
    from PIL import Image, ImageDraw, ImageFont

    img = Image.new("RGB", (1000, 700), "white")
    draw = ImageDraw.Draw(img)
    try:
        font_big = ImageFont.truetype(font_path, 44)
        font_small = ImageFont.truetype(font_path, 26)
    except Exception:
        font_big = ImageFont.load_default()
        font_small = ImageFont.load_default()
    draw.text((60, 50), "거래명세서 (스캔본)", fill="black", font=font_big)
    draw.text((60, 140), "거래처: 스캔상사     작성일자: 2026-12-20", fill="black", font=font_small)
    draw.line((60, 200, 940, 200), fill="black", width=3)
    rows = [
        "품목                수량    단가     합계금액",
        "복사용지             5    3,500    17,500",
        "테이프               2    1,500     3,000",
    ]
    y = 230
    for row in rows:
        draw.text((60, y), row, fill="black", font=font_small)
        y += 60
    draw.rectangle((50, 190, 950, 460), outline="black", width=3)
    img.save(path, "PDF", resolution=100.0)


def main() -> int:
    os.makedirs(OUT_DIR, exist_ok=True)
    font_path = register_korean_font()
    make_table_pdf(os.path.join(OUT_DIR, "sample_01_table.pdf"))
    make_lines_pdf(os.path.join(OUT_DIR, "sample_02_lines.pdf"))
    make_receipt_pdf(os.path.join(OUT_DIR, "sample_03_receipt.pdf"))
    make_csv(os.path.join(OUT_DIR, "sample_04_csv.csv"))
    make_txt(os.path.join(OUT_DIR, "sample_05_text.txt"))
    make_scanned_pdf(os.path.join(OUT_DIR, "sample_06_scanned.pdf"), font_path)
    for name in sorted(os.listdir(OUT_DIR)):
        p = os.path.join(OUT_DIR, name)
        print(f"{name}  {os.path.getsize(p):,} bytes")
    return 0


if __name__ == "__main__":
    sys.exit(main())
