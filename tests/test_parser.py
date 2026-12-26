import datetime as dt
import os

import pytest

from invoice2excel import parser as P


# ---------------------------------------------------------------------------
# 기본 함수
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "text,expected",
    [
        ("3,000원", 3000),
        (" 12,500 ", 12500),
        ("10개", 10),
        ("2잔", 2),
        ("3박스", 3),
        ("₩4,500", 4500),
        ("1,000.5", 1000.5),
        ("(1,200)", -1200),
        ("-", None),
        ("", None),
        (None, None),
        ("가격", None),
        ("2026-12-01", None),
        ("10 3,000", None),
        ("1m", None),
    ],
)
def test_parse_number(text, expected):
    assert P.parse_number(text) == expected


@pytest.mark.parametrize(
    "text,expected",
    [
        ("2026-12-01", dt.date(2026, 12, 1)),
        ("2026.12.5", dt.date(2026, 12, 5)),
        ("2026/1/9", dt.date(2026, 1, 9)),
        ("2026년 12월 5일", dt.date(2026, 12, 5)),
        ("20261205", dt.date(2026, 12, 5)),
        ("작성일자: 2026-12-08", dt.date(2026, 12, 8)),
        ("2026-13-40", None),
        ("12345", None),
        ("", None),
        (None, None),
    ],
)
def test_parse_date(text, expected):
    assert P.parse_date(text) == expected


def test_clean_vendor_stops_at_next_label():
    assert P.clean_vendor("(주)미래상사  작성일자: 2026-12-01") == "(주)미래상사"
    assert P.clean_vendor("한빛문구 사업자등록번호: 123-45-67890") == "한빛문구"
    assert P.clean_vendor("   ") == ""
    assert P.clean_vendor("2026-12-01") == ""
    assert P.clean_vendor("12345") == ""
    assert P.clean_vendor("대표상사") == "대표상사"


def test_extract_kv_supports_spaces_and_variants():
    pairs = dict(P._extract_kv("품목: A4용지  수량: 10  단가: 3,000  합계금액: 33,000"))
    assert pairs["품목"] == "A4용지"
    assert pairs["수량"] == "10"
    assert pairs["단가"] == "3,000"
    assert pairs["합계금액"] == "33,000"


def test_extract_kv_document_total_keys():
    pairs = dict(P._extract_kv("총 합계금액: 81,400"))
    assert "총합계금액" in pairs
    assert pairs["총합계금액"] == "81,400"
    pairs = dict(P._extract_kv("공급가액 합계: 74,000"))
    assert pairs.get("공급가액합계") == "74,000"
    pairs = dict(P._extract_kv("VAT: 300  공급단가: 3,000"))
    assert pairs["vat"] == "300"
    assert pairs["공급단가"] == "3,000"


def test_standalone_date_with_weekday_and_time():
    assert P._standalone_date("2026-12-15 (화)") == dt.date(2026, 12, 15)
    assert P._standalone_date("[2026-12-15 14:22]") == dt.date(2026, 12, 15)
    assert P._standalone_date("2026-12-15 A4용지 10 3,000") is None


def test_header_cell_mapping():
    assert P._map_header_cell("품목") == "item"
    assert P._map_header_cell("품명") == "item"
    assert P._map_header_cell("수량(개)") == "qty"
    assert P._map_header_cell("단가") == "unit_price"
    assert P._map_header_cell("공급가액") == "supply"
    assert P._map_header_cell("부가세") == "vat"
    assert P._map_header_cell("합계금액") == "total"
    assert P._map_header_cell("금액") == "amount"
    m = P._map_header_row(["날짜", "거래처", "품목", "수량", "단가", "금액"])
    assert m["date"] == 0 and m["vendor"] == 1 and m["item"] == 2 and m["qty"] == 3 and m["unit_price"] == 4
    assert m["supply"] == 5  # 금액 한 열뿐이면 공급가액으로 본다
    m2 = P._map_header_row(["품목", "수량", "단가", "공급가액", "금액"])
    assert m2["supply"] == 3 and m2["total"] == 4
    assert P._map_header_row(["거래명세서", "", ""]) is None


def test_summary_label():
    assert P._is_summary_label("합계")
    assert P._is_summary_label("합 계")
    assert P._is_summary_label("공급가액 합계")
    assert not P._is_summary_label("합계표")
    assert not P._is_summary_label("A4용지")


def test_resolve_amounts_rules():
    notes = []
    q, u, s, v, t = P.resolve_amounts({"qty": 10, "unit_price": 3000}, notes)
    assert (q, u, s, v, t) == (10, 3000, 30000, None, 30000)
    assert any("수량×단가" in n for n in notes)

    notes = []
    q, u, s, v, t = P.resolve_amounts({"supply": 10000, "vat": 1000}, notes)
    assert (s, v, t) == (10000, 1000, 11000)

    notes = []
    q, u, s, v, t = P.resolve_amounts({"total": 11000}, notes)
    assert (s, v, t) == (10000, 1000, 11000)
    assert any("역산" in n for n in notes)

    notes = []
    q, u, s, v, t = P.resolve_amounts({"supply": 9000, "total": 9900}, notes)
    assert (s, v, t) == (9000, 900, 9900)

    notes = []
    q, u, s, v, t = P.resolve_amounts({"amount": 5000}, notes)
    assert (s, v, t) == (5000, None, 5000)


def test_amounts_from_tail_rules():
    assert P._amounts_from_tail([5000], ["5,000원"])[0] == {"supply": 5000, "total": 5000}

    amt, notes = P._amounts_from_tail([3, 12000], ["3", "12,000"])
    assert amt == {"qty": 3, "unit_price": 12000, "supply": 36000, "total": 36000}

    amt, notes = P._amounts_from_tail([2, 9000], ["2잔", "9,000원"])
    assert amt["qty"] == 2 and amt["total"] == 9000 and amt["supply"] == 9000 and amt["unit_price"] == 4500

    amt, _ = P._amounts_from_tail([3, 12000, 36000], ["3", "12,000", "36,000"])
    assert amt["supply"] == 36000 and amt["total"] == 36000 and "vat" not in amt

    amt, _ = P._amounts_from_tail([3, 12000, 39600], ["3", "12,000", "39,600"])
    assert amt["total"] == 39600 and amt["supply"] == 36000 and amt["vat"] == 3600

    amt, _ = P._amounts_from_tail([3, 12000, 36000, 39600], ["3", "12,000", "36,000", "39,600"])
    assert amt == {"qty": 3, "unit_price": 12000, "supply": 36000, "vat": 3600, "total": 39600}

    amt, _ = P._amounts_from_tail([3, 12000, 36000, 3600], ["3", "12,000", "36,000", "3,600"])
    assert amt == {"qty": 3, "unit_price": 12000, "supply": 36000, "vat": 3600, "total": 39600}

    amt, _ = P._amounts_from_tail([10, 3300, 33000, 3300, 36300], ["10", "3,300", "33,000", "3,300", "36,300"])
    assert amt == {"qty": 10, "unit_price": 3300, "supply": 33000, "vat": 3300, "total": 36300}


# ---------------------------------------------------------------------------
# 텍스트 줄 파서 (합성 텍스트)
# ---------------------------------------------------------------------------


def _parse_text(text: str) -> P.ParseResult:
    res = P.ParseResult(source_file="memory.txt", source_type="TXT")
    dv, dd = P.extract_doc_meta(text)
    res.doc_vendor, res.doc_date = dv, dd
    P._parse_text_lines(text, res)
    P.validate_result(res)
    return res


def test_text_single_line_kv_records():
    text = (
        "거래처: 테스트상사\n"
        "날짜: 2026-11-01\n"
        "품목: A4용지  수량: 10  단가: 3,000  공급가액: 30,000  부가세: 3,000  합계금액: 33,000\n"
        "품목: 볼펜  수량: 5  단가: 1,000  공급가액: 5,000  부가세: 500  합계금액: 5,500\n"
    )
    r = _parse_text(text)
    assert len(r.items) == 2
    assert r.items[0].vendor == "테스트상사"
    assert r.items[0].date == dt.date(2026, 11, 1)
    assert r.items[0].item == "A4용지"
    assert (r.items[0].qty, r.items[0].unit_price, r.items[0].supply, r.items[0].vat, r.items[0].total) == (
        10, 3000, 30000, 3000, 33000,
    )
    assert r.items[1].item == "볼펜" and r.items[1].total == 5500
    assert not r.issues


def test_text_kv_vertical_blocks_with_blank_lines():
    text = (
        "가맹점: 카페 온도\n"
        "거래일자: 2026-10-05\n"
        "\n"
        "품목: 아메리카노\n수량: 2\n단가: 4,500\n공급가액: 9,000\n부가세: 900\n합계금액: 9,900\n"
        "\n"
        "품목: 카페라떼\n수량: 1\n단가: 5,000\n공급가액: 5,000\n부가세: 500\n합계금액: 5,500\n"
        "\n"
        "총 합계금액: 15,400\n"
    )
    r = _parse_text(text)
    assert [it.item for it in r.items] == ["아메리카노", "카페라떼"]
    assert r.items[0].vendor == "카페 온도"
    assert r.items[0].date == dt.date(2026, 10, 5)
    assert r.doc_totals.get("total") == 15400
    assert not r.issues


def test_text_multi_vendor_state_changes():
    text = (
        "거래처: 별빛오피스\n날짜: 2026-12-03\n\n"
        "HDMI 케이블   3   7,000   21,000   2,100   23,100\n\n"
        "거래처: 동백문구\n날짜: 2026-12-07\n\n"
        "파일 정리함   2   8,500   17,000   1,700   18,700\n"
    )
    r = _parse_text(text)
    assert len(r.items) == 2
    assert r.items[0].vendor == "별빛오피스" and r.items[0].date == dt.date(2026, 12, 3)
    assert r.items[1].vendor == "동백문구" and r.items[1].date == dt.date(2026, 12, 7)


def test_text_receipt_compact_line_with_won():
    text = "가맹점: 카페 온도\n날짜: 2026-12-05\n아메리카노 2잔 9,000원\n"
    r = _parse_text(text)
    assert len(r.items) == 1
    it = r.items[0]
    assert it.item == "아메리카노" and it.qty == 2 and it.total == 9000 and it.unit_price == 4500


def test_text_multiplication_pattern():
    text = "거래처: 별빛오피스\n날짜: 2026-12-06\n노트북 거치대 2개 × 15,000원 = 30,000원\n"
    r = _parse_text(text)
    assert len(r.items) == 1
    it = r.items[0]
    assert it.item == "노트북 거치대"
    assert (it.qty, it.unit_price, it.supply, it.total) == (2, 15000, 30000, 30000)


def test_text_borderless_header_mapping():
    text = (
        "거래처: 테스트상사\n작성일자: 2026-09-09\n"
        "품목  수량  단가  공급가액  부가세  합계금액\n"
        "A4 복사용지  4  2,500  10,000  1,000  11,000\n"
        "테이프  2  1,500  3,000  300  3,300\n"
    )
    r = _parse_text(text)
    assert [it.item for it in r.items] == ["A4 복사용지", "테이프"]
    assert r.items[0].supply == 10000 and r.items[1].total == 3300
    assert all(it.vendor == "테스트상사" for it in r.items)


def test_text_inline_date_and_company_vendor():
    text = "2026-12-01 (주)한빛문구 A4용지 10 3,500 35,000 3,500 38,500\n"
    r = _parse_text(text)
    assert len(r.items) == 1
    it = r.items[0]
    assert it.vendor == "(주)한빛문구"
    assert it.item == "A4용지"
    assert it.date == dt.date(2026, 12, 1)
    assert it.total == 38500


def test_text_summary_row_captured_not_item():
    text = "거래처: 테스트\n날짜: 2026-12-01\n품목   수량   단가   공급가액   부가세   합계금액\nA4용지   2   1,000   2,000   200   2,200\n합계   2,000   200   2,200\n"
    r = _parse_text(text)
    assert len(r.items) == 1
    assert r.doc_totals.get("total") == 2200
    assert not r.issues


def test_arithmetic_mismatch_warning():
    text = "거래처: 테스트\n날짜: 2026-12-01\nA4용지   2   1,000   5,000   500   5,500\n"
    r = _parse_text(text)
    assert len(r.items) == 1
    warnings = [i for i in r.issues if i.level == "주의"]
    assert any("수량×단가" in i.message for i in warnings)


def test_supply_vat_total_mismatch_warning():
    text = "거래처: 테스트\n날짜: 2026-12-01\n품목: A4용지\n수량: 1\n단가: 10,000\n공급가액: 10,000\n부가세: 1,000\n합계금액: 12,000\n"
    r = _parse_text(text)
    assert any("합계금액" in i.message and i.level == "주의" for i in r.issues)


def test_missing_vendor_fallback_and_warning():
    text = "날짜: 2026-12-01\nA4용지   2   1,000   2,000   200   2,200\n"
    r = _parse_text(text)
    assert r.items[0].vendor == "(거래처 미확인)"
    assert any(i.location == "거래처" for i in r.issues)


def test_negative_amount_warning():
    text = "거래처: 테스트\n날짜: 2026-12-01\nA4용지   1   1,000   -1,000   -100   -1,100\n"
    r = _parse_text(text)
    assert any("음수" in i.message for i in r.issues)


def test_doc_total_mismatch_warning():
    text = "거래처: 테스트\n날짜: 2026-12-01\nA4용지   2   1,000   2,000   200   2,200\n총 합계금액: 9,999\n"
    r = _parse_text(text)
    assert any(i.location == "문서 합계행" and "다릅니다" in i.message for i in r.issues)


def test_no_items_produces_error():
    r = _parse_text("거래명세서\n이 문서에는 표가 없습니다.\n")
    assert not r.items
    assert any(i.level == "오류" for i in r.issues)


# ---------------------------------------------------------------------------
# 샘플 파일 파싱
# ---------------------------------------------------------------------------


def test_sample_01_table_pdf(samples_dir):
    r = P.parse_file(os.path.join(samples_dir, "sample_01_table.pdf"))
    assert len(r.items) == 3
    assert r.doc_vendor == "(주)미래상사"
    assert r.doc_date == dt.date(2026, 12, 1)
    assert [it.item for it in r.items] == ["A4 복사용지", "볼펜(검정)", "스테이플러"]
    assert [it.supply for it in r.items] == [35000, 16000, 13000]
    assert [it.vat for it in r.items] == [3500, 1600, 1300]
    assert [it.total for it in r.items] == [38500, 17600, 14300]
    assert sum(it.total for it in r.items) == 70400
    assert r.doc_totals == {"supply": 64000, "vat": 6400, "total": 70400}
    assert not r.issues  # 합계행은 품목으로 세지 않고, 합계도 일치
    assert all(it.vendor == "(주)미래상사" and it.date == dt.date(2026, 12, 1) for it in r.items)


def test_sample_02_lines_pdf(samples_dir):
    r = P.parse_file(os.path.join(samples_dir, "sample_02_lines.pdf"))
    assert len(r.items) == 3
    assert r.doc_vendor == "대성전자상회"
    assert [it.item for it in r.items] == ["무선 마우스", "USB-C 케이블 1m", "모니터 받침대"]
    assert r.items[0].qty == 3 and r.items[0].unit_price == 12000
    assert r.items[0].supply == 36000 and r.items[0].vat == 3600 and r.items[0].total == 39600
    assert sum(it.total for it in r.items) == 81400
    assert r.doc_totals.get("total") == 81400
    assert not r.issues


def test_sample_03_receipt_pdf(samples_dir):
    r = P.parse_file(os.path.join(samples_dir, "sample_03_receipt.pdf"))
    assert len(r.items) == 2
    assert r.doc_vendor == "카페 온도"
    assert r.doc_date == dt.date(2026, 12, 15)
    assert [it.item for it in r.items] == ["아메리카노", "카페라떼"]
    assert [it.total for it in r.items] == [9900, 5500]
    assert r.doc_totals.get("total") == 15400
    assert not r.issues


def test_sample_04_csv(samples_dir):
    r = P.parse_file(os.path.join(samples_dir, "sample_04_csv.csv"))
    assert len(r.items) == 4
    assert [it.vendor for it in r.items] == ["별빛오피스", "별빛오피스", "동백문구", "카페 온도"]
    assert r.items[0].date == dt.date(2026, 12, 2)
    assert r.items[3].item == "아메리카노" and r.items[3].total == 9900
    assert not r.issues


def test_sample_05_txt(samples_dir):
    r = P.parse_file(os.path.join(samples_dir, "sample_05_text.txt"))
    assert len(r.items) == 2
    assert r.items[0].vendor == "별빛오피스" and r.items[0].date == dt.date(2026, 12, 3)
    assert r.items[0].item == "HDMI 케이블" and r.items[0].total == 23100
    assert r.items[1].vendor == "동백문구" and r.items[1].date == dt.date(2026, 12, 7)
    assert r.items[1].item == "파일 정리함" and r.items[1].total == 18700
    assert not r.issues


def test_sample_06_scanned_pdf_reports_error(samples_dir):
    r = P.parse_file(os.path.join(samples_dir, "sample_06_scanned.pdf"))
    assert not r.items
    errs = [i for i in r.issues if i.level == "오류"]
    assert len(errs) == 1
    assert "스캔" in errs[0].message


# ---------------------------------------------------------------------------
# CSV · TXT · 기타 파일 처리
# ---------------------------------------------------------------------------


def test_csv_cp949_and_semicolon(tmp_path):
    text = "거래일자;거래처명;품명;수량;단가;공급가액;세액;합계\n2026-08-01;테스트상회;노트;2;1,000;2,000;200;2,200\n"
    p = tmp_path / "cp949.csv"
    p.write_bytes(text.encode("cp949"))
    r = P.parse_file(str(p))
    assert len(r.items) == 1
    it = r.items[0]
    assert it.date == dt.date(2026, 8, 1) and it.vendor == "테스트상회" and it.item == "노트"
    assert (it.qty, it.unit_price, it.supply, it.vat, it.total) == (2, 1000, 2000, 200, 2200)
    assert not r.issues


def test_csv_meta_rows_before_header(tmp_path):
    text = "거래처,테스트상회\n작성일자,2026-08-02\n\n날짜,품목,수량,단가,금액\n2026-08-02,노트,3,1000,3000\n"
    p = tmp_path / "meta.csv"
    p.write_text(text, encoding="utf-8-sig")
    r = P.parse_file(str(p))
    assert len(r.items) == 1
    assert r.items[0].vendor == "테스트상회"
    assert r.items[0].date == dt.date(2026, 8, 2)
    assert r.items[0].supply == 3000 and r.items[0].total == 3000


def test_csv_without_header_is_error(tmp_path):
    p = tmp_path / "noheader.csv"
    p.write_text("2026-08-01,테스트,노트,2,1000,2000\n", encoding="utf-8")
    r = P.parse_file(str(p))
    assert not r.items
    assert any(i.level == "오류" and "열 이름" in i.message for i in r.issues)


def test_txt_cp949(tmp_path):
    text = "거래처: 테스트상사\n날짜: 2026-08-03\n노트   2   1,000   2,000   200   2,200\n"
    p = tmp_path / "cp949.txt"
    p.write_bytes(text.encode("cp949"))
    r = P.parse_file(str(p))
    assert len(r.items) == 1 and r.items[0].item == "노트" and r.items[0].total == 2200


def test_missing_file_and_unsupported_extension(tmp_path):
    r = P.parse_file(str(tmp_path / "없는파일.pdf"))
    assert not r.items and r.issues[0].level == "오류" and "찾을 수 없습니다" in r.issues[0].message

    other = tmp_path / "memo.xlsx"
    other.write_bytes(b"PK\x03\x04")
    r2 = P.parse_file(str(other))
    assert not r2.items and "지원하지 않는" in r2.issues[0].message


def test_empty_files(tmp_path):
    for name in ("empty.csv", "empty.txt"):
        p = tmp_path / name
        p.write_text("", encoding="utf-8")
        r = P.parse_file(str(p))
        assert not r.items and any(i.level == "오류" for i in r.issues)
