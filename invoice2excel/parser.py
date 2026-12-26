"""거래명세서·영수증(PDF/CSV/TXT) 텍스트 파서.

100% 로컬에서만 동작한다. 외부 OCR API·서버·인터넷을 쓰지 않는다.

PDF 읽기 순서
    1) pdfplumber (설치되어 있으면) - 글자/표 추출
    2) pypdf (pdfplumber가 없을 때 대체)
글자가 없는 스캔 이미지 PDF는 읽지 못하므로 '파싱_오류_확인'에 기록한다.

지원하는 거래 내역 형태
    - 표(grid) 형태: 품목 / 수량 / 단가 / 공급가액 / 부가세 / 합계금액 열
    - 구분선 없는 표(텍스트 줄): "품목  수량  단가  공급가액  부가세  합계금액"
    - '키: 값' 블록: 품목: / 수량: / 단가: / 공급가액: / 부가세: / 합계금액:
    - 한 줄 요약형: "아메리카노 2잔 9,000원", "품목 2개 × 4,500원 = 9,000원"
    - CSV: 첫 줄(또는 상위 몇 줄 안)에 열 이름이 있는 표
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import os
import re
from dataclasses import dataclass, field
from typing import Optional

SUPPORTED_EXTENSIONS = (".pdf", ".csv", ".txt")

# ---------------------------------------------------------------------------
# 자료 구조
# ---------------------------------------------------------------------------


@dataclass
class LineItem:
    source_file: str
    source_type: str
    date: Optional[dt.date] = None
    vendor: str = ""
    item: str = ""
    qty: Optional[float] = None
    unit_price: Optional[float] = None
    supply: Optional[float] = None
    vat: Optional[float] = None
    total: Optional[float] = None
    note: str = ""


@dataclass
class Issue:
    source_file: str
    level: str  # "오류" | "주의"
    location: str
    message: str


@dataclass
class ParseResult:
    source_file: str
    source_type: str
    items: list[LineItem] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)
    doc_date: Optional[dt.date] = None
    doc_vendor: str = ""
    doc_totals: dict = field(default_factory=dict)
    page_count: int = 0
    text_chars: int = 0


# ---------------------------------------------------------------------------
# 숫자·날짜·문자열 정리
# ---------------------------------------------------------------------------

_COUNT_UNITS = r"(원|개|EA|ea|박스|잔|매|장|권|세트|BOX|box|주|명|건|회|시간|%)"


def _clean_cell(value) -> str:
    """셀/줄 안의 줄바꿈·연속 공백을 하나의 공백으로 정리."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\u00a0", " ")).strip()


def _clean_text(value) -> str:
    if value is None:
        return ""
    s = _clean_cell(value)
    return s.strip(" |:：;,·")


def _clean_num(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    if f.is_integer():
        return int(f)
    return round(f, 4)


def parse_number(text) -> Optional[float]:
    """'3,000원', '10개', '(1,000)', '₩12,500' 같은 값을 숫자로 바꾼다."""
    if text is None:
        return None
    if isinstance(text, bool):
        return None
    if isinstance(text, (int, float)):
        return _clean_num(text)
    s = str(text).replace("\u00a0", " ").strip()
    if not s:
        return None
    # '₩ 3,000', '3,000 원'처럼 부호·단위 앞뒤의 공백만 허용한다. '10 3,000'처럼 숫자 두 개가 공백으로 이어진 값은 숫자 하나로 보지 않는다.
    s = re.sub(r"^([₩$])\s+", r"\1", s)
    if re.search(r"\d\s+\d", s):
        return None
    compact = s.replace(" ", "")
    if compact in {"-", "—", "–", "―", ".", "/", "N/A", "n/a", "없음", "해당없음"}:
        return None
    negative = False
    if compact.startswith("(") and compact.endswith(")"):
        negative = True
        compact = compact[1:-1]
    compact = re.sub(r"^[₩$]", "", compact)
    compact = re.sub(r"[-–—]$", "", compact)
    compact = re.sub(_COUNT_UNITS + r"$", "", compact)
    compact = compact.replace(",", "")
    if not re.fullmatch(r"[-+]?\d+(?:\.\d+)?", compact):
        return None
    val = float(compact)
    if negative:
        val = -val
    return _clean_num(val)


_DATE_TOKEN_PATTERN = (
    r"(?:\d{4}\s*[-./]\s*\d{1,2}\s*[-./]\s*\d{1,2}"
    r"|\d{4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일"
    r"|(?<!\d)\d{8}(?!\d))"
)
_DATE_RE_1 = re.compile(r"(?<!\d)(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})(?!\d)")
_DATE_RE_2 = re.compile(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일")
_DATE_RE_3 = re.compile(r"(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)")


def parse_date(text) -> Optional[dt.date]:
    """'2026-12-01', '2026.12.5', '2026년 12월 5일', '20261205' → date."""
    if text is None:
        return None
    if isinstance(text, dt.datetime):
        return text.date()
    if isinstance(text, dt.date):
        return text
    s = str(text).strip()
    if not s:
        return None
    for rx in (_DATE_RE_1, _DATE_RE_2, _DATE_RE_3):
        m = rx.search(s)
        if not m:
            continue
        y, mo, d = map(int, m.groups())
        if 1990 <= y <= 2100:
            try:
                return dt.date(y, mo, d)
            except ValueError:
                return None
    return None


def _looks_like_date_token(tok: str) -> bool:
    s = str(tok or "").strip()
    if not s or parse_date(s) is None:
        return False
    return bool(re.match(r"^[\[\(]?\s*(?:\d{4}\s*[-./]\s*\d{1,2}\s*[-./]\s*\d{1,2}|\d{4}\s*년|\d{8})", s))


_TIME_TOKEN_RE = re.compile(r"^\d{1,2}:\d{2}(?::\d{2})?$")
_TIME_INLINE_RE = re.compile(r"\b\d{1,2}:\d{2}(?::\d{2})?\b")


def _standalone_date(line: str) -> Optional[dt.date]:
    """줄 전체가 날짜뿐이면(예: '2026-12-15', '[2026-12-15 14:22]') 그 날짜를 돌려준다."""
    s = line.strip()
    if not s or len(s) > 32:
        return None
    m = re.search(_DATE_TOKEN_PATTERN, s)
    if not m:
        return None
    rest = s[: m.start()] + s[m.end():]
    rest = _TIME_INLINE_RE.sub("", rest)
    rest = re.sub(r"(?<![가-힣])(일자|날짜|거래일|작성일)(?![가-힣])", "", rest)
    rest = re.sub(r"[\(\[\s]*(?:[월화수목금토일](?:요일)?)?[\)\]\s]*", "", rest)
    rest = re.sub(r"[\s\[\]\(\)<>{}|/,.\-–—:~·•]", "", rest)
    if rest:
        return None
    return parse_date(m.group(0))


# ---------------------------------------------------------------------------
# 거래처 · 날짜 머리말(문서 정보)
# ---------------------------------------------------------------------------

_VENDOR_PRIORITY = {
    "거래처명": 3, "거래처": 3, "공급받는자": 3, "공급받는분": 3,
    "받는분": 3, "받는처": 3, "고객명": 3,
    "가맹점명": 2, "가맹점": 2, "상호": 2, "업체명": 2, "업체": 2,
    "공급자": 1, "판매자": 1,
}

_VENDOR_STOP_RE = re.compile(
    r"(?:작성일자|작성일|거래일자|거래일|날짜|사업자등록번호|사업자|등록번호|전화번호|전화|연락처|TEL|Tel|tel|주소|합계금액|합계|총액|품목|수량|단가|업태|종목|대표자)(?=\s|[:：]|$)"
    r"|대표(?=\s*[:：])"
)


def clean_vendor(value) -> str:
    s = _clean_cell(value)
    if not s:
        return ""
    s = re.split(r"\s{2,}", s)[0].strip()
    m = _VENDOR_STOP_RE.search(s)
    if m:
        if m.start() == 0:
            return ""
        s = s[: m.start()].strip()
    s = s.strip(" :：|,;")
    if not s or len(s) < 1:
        return ""
    if parse_number(s) is not None or parse_date(s) is not None:
        return ""
    if s.isdigit():
        return ""
    if len(s) > 40:
        s = s[:40].strip()
    return s


_VENDOR_SEARCH_RE = re.compile(
    r"(?:^|(?<=[\s|]))(거래처명|거래처|공급받는자|공급받는분|받는분|받는처|고객명|가맹점명|가맹점|상호|업체명|업체|공급자|판매자)"
    r"(?:\s*[:：]\s*|\s+)([^\n|]+)",
    re.M,
)
_DATE_LABEL_RE = re.compile(
    r"(?:작성일자|작성일|거래일자|거래일|날짜|일자)\s*(?:[:：]\s*|\s+)?(" + _DATE_TOKEN_PATTERN + r")"
)


def extract_doc_meta(text: str) -> tuple[str, Optional[dt.date]]:
    """본문 전체에서 대표 거래처명과 기준 날짜를 찾는다."""
    vendor = ""
    best_pri = 0
    for m in _VENDOR_SEARCH_RE.finditer(text or ""):
        label = m.group(1)
        val = clean_vendor(m.group(2))
        pri = _VENDOR_PRIORITY.get(label, 1)
        if val and pri > best_pri:
            vendor = val
            best_pri = pri
    date = None
    m = _DATE_LABEL_RE.search(text or "")
    if m:
        date = parse_date(m.group(1))
    if date is None:
        date = parse_date(text or "")
    return vendor, date


def _state_label_field(label: str):
    """정확히 라벨만 있는 셀(예: '거래처', '작성일자')을 필드로 바꾼다."""
    lab = re.sub(r"[\s:：]+", "", str(label or ""))
    if not lab:
        return None
    if lab in _VENDOR_PRIORITY and lab not in ("공급받는분",):
        return ("vendor", _VENDOR_PRIORITY[lab])
    if lab in ("공급받는분", "받는처", "고객명"):
        return ("vendor", 3)
    if lab in ("작성일자", "작성일", "거래일자", "거래일", "날짜", "일자", "일시"):
        return ("date", 0)
    return None


def _doc_meta_from_label_row(row) -> tuple[str, Optional[dt.date]]:
    """['거래처', '(주)미래상사', '작성일자', '2026-12-01'] 같은 줄에서 머리말 추출."""
    cells = [_clean_cell(c) for c in (row or [])]
    vendor = ""
    vendor_pri = 0
    date = None
    for i, c in enumerate(cells):
        if not c:
            continue
        info = _state_label_field(c)
        if not info:
            continue
        kind, pri = info
        val = ""
        for nxt in cells[i + 1:]:
            if nxt:
                val = nxt
                break
        if kind == "vendor":
            v = clean_vendor(val)
            if v and pri > vendor_pri:
                vendor = v
                vendor_pri = pri
        elif kind == "date":
            d = parse_date(val)
            if d:
                date = d
    return vendor, date


# ---------------------------------------------------------------------------
# '키: 값' 패턴
# ---------------------------------------------------------------------------

_KV_KEY_ALIASES = {
    "품목명": "item", "품목": "item", "품명": "item", "상품명": "item", "내역": "item", "항목": "item",
    "수량": "qty", "단가": "unit_price", "공급단가": "unit_price",
    "공급가액합계": "_doc_supply", "부가세합계": "_doc_vat", "세액합계": "_doc_vat",
    "공급가액": "supply", "공급가": "supply", "과세표준": "supply",
    "부가세": "vat", "세액": "vat", "vat": "vat",
    "총합계금액": "doc_total", "총합계": "doc_total",
    "합계금액": "total", "총액": "total", "총금액": "total", "합계": "total", "금액": "amount",
    "거래처명": "vendor", "거래처": "vendor", "공급받는자": "vendor", "공급받는분": "vendor",
    "받는분": "vendor", "받는처": "vendor", "고객명": "vendor",
    "가맹점명": "vendor", "가맹점": "vendor", "상호": "vendor", "업체명": "vendor", "업체": "vendor",
    "공급자": "vendor", "판매자": "vendor",
    "작성일자": "date", "작성일": "date", "거래일자": "date", "거래일": "date",
    "날짜": "date", "일자": "date", "일시": "date",
}
_KV_KEY_PRIORITY = {k: _VENDOR_PRIORITY.get(k, 2) for k in _KV_KEY_ALIASES if _KV_KEY_ALIASES[k] == "vendor"}


def _norm_key(k: str) -> str:
    return re.sub(r"[\s:：]+", "", str(k)).lower()


_KV_ALIASES_NORM = {_norm_key(k): v for k, v in _KV_KEY_ALIASES.items()}
_KV_PRIORITY_NORM = {_norm_key(k): v for k, v in _KV_KEY_PRIORITY.items()}


def _flex_key(k: str) -> str:
    return r"\s*".join(re.escape(ch) for ch in k)


_KV_KEYS_SORTED = sorted(_KV_KEY_ALIASES.keys(), key=lambda x: (len(x.replace(" ", "")), len(x)), reverse=True)
_KV_RE = re.compile(
    r"(?<![가-힣A-Za-z0-9])(?:" + "|".join(_flex_key(k) for k in _KV_KEYS_SORTED) + r")\s*[:：]\s*",
    re.IGNORECASE,
)


def _extract_kv(line: str) -> list[tuple[str, str]]:
    """'품목: A4용지  수량: 10' 같은 줄에서 (정규화 키, 값) 목록을 뽑는다."""
    matches = list(_KV_RE.finditer(line))
    if not matches:
        return []
    out = []
    for i, m in enumerate(matches):
        start = m.end()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(line)
        key = _norm_key(m.group(0))
        val = line[start:end].strip().strip("|").strip()
        out.append((key, val))
    return out


# ---------------------------------------------------------------------------
# 표 머리글(열) 매핑
# ---------------------------------------------------------------------------


def _map_header_cell(cell):
    if cell is None:
        return None
    h = re.sub(r"\s+", "", str(cell)).lower()
    if not h:
        return None
    h = re.sub(r"[\(\[].*?[\)\]]", "", h).strip(".:：*")
    if not h:
        return None
    if h in {"no", "no.", "번호", "순번", "연번", "#", "seq"}:
        return "seq"
    if any(k in h for k in ("날짜", "일자", "거래일", "작성일", "일시", "date")):
        return "date"
    if any(k in h for k in ("거래처", "업체", "상호", "공급받는", "고객", "가맹점", "vendor", "클라이언트")):
        return "vendor"
    if any(k in h for k in ("품목", "품명", "상품명", "내역", "항목", "물품", "item")):
        return "item"
    if h in {"수량", "개수", "qty", "quantity"} or "수량" in h:
        return "qty"
    if any(k in h for k in ("단가", "unitprice", "unit_price", "price")):
        return "unit_price"
    if any(k in h for k in ("부가세", "세액", "vat")):
        return "vat"
    if any(k in h for k in ("공급가액", "공급가", "공급금액", "과세표준", "supply")):
        return "supply"
    if any(k in h for k in ("합계금액", "총금액", "총액", "총합계", "합계", "total", "청구금액", "매출금액", "판매금액")):
        return "total"
    if h in {"금액", "amount"} or h.endswith("금액"):
        return "amount"
    if any(k in h for k in ("비고", "메모", "note")):
        return "note"
    return None


def _resolve_amount_field(mapping: dict) -> dict:
    m = dict(mapping)
    if "amount" in m:
        if "supply" not in m and "total" not in m:
            m["supply"] = m.pop("amount")
        elif "total" not in m:
            m["total"] = m.pop("amount")
        elif "supply" not in m:
            m["supply"] = m.pop("amount")
        else:
            m.pop("amount")
    return m


def _valid_header_map(mapping: Optional[dict]) -> bool:
    if not mapping:
        return False
    cols = {k for k in mapping if not k.startswith("_")}
    if "item" not in cols:
        return False
    return any(k in cols for k in ("qty", "unit_price", "supply", "vat", "total")) and len(cols) >= 2


def _map_header_row(cells) -> Optional[dict]:
    mapping: dict = {}
    for idx, c in enumerate(cells or []):
        f = _map_header_cell(c)
        if f and f not in mapping:
            mapping[f] = idx
    mapping = _resolve_amount_field(mapping)
    if _valid_header_map(mapping):
        return mapping
    return None


_SUMMARY_EXACT_RE = re.compile(
    r"^(?:합계|소계|총계|총합계|계|일계|월계|누계|공급가액합계|부가세합계|세액합계|합계금액|총합계금액|총합계)$"
)


def _is_summary_label(text) -> bool:
    t = re.sub(r"[\s:：=\-–—_]+", "", str(text or ""))
    if not t:
        return False
    return bool(_SUMMARY_EXACT_RE.fullmatch(t))


# ---------------------------------------------------------------------------
# 금액 계산 규칙
# ---------------------------------------------------------------------------


def _num_or_none(v):
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return _clean_num(v)
    return parse_number(v)


def resolve_amounts(raw: dict, notes: list[str]):
    """수량·단가·공급가액·부가세·합계금액 중 비어 있는 값을 가능한 범위에서 채운다.

    원칙
        - 부가세는 지어내지 않는다. (없으면 None 유지, 합계=공급가액)
        - '금액' 한 열만 있으면 공급가액=합계금액으로 기록한다.
        - 합계금액만 있고 공급가액·부가세가 없으면 부가세 10% 포함으로 보고 역산한다.
    """
    qty = _num_or_none(raw.get("qty"))
    unit = _num_or_none(raw.get("unit_price"))
    supply = _num_or_none(raw.get("supply"))
    vat = _num_or_none(raw.get("vat"))
    total = _num_or_none(raw.get("total"))
    amount = _num_or_none(raw.get("amount"))

    if amount is not None:
        if supply is None and total is None:
            supply = total = amount
            notes.append("금액만 있어 공급가액=합계금액으로 기록")
        elif total is None:
            total = amount
        elif supply is None:
            supply = amount

    if supply is None and qty is not None and unit is not None:
        supply = qty * unit
        notes.append("공급가액 자동계산(수량×단가)")

    if supply is not None and total is None:
        if vat is not None:
            total = supply + vat
        else:
            total = supply

    if supply is None and total is not None:
        if vat is not None:
            supply = total - vat
        else:
            supply = int(round(total / 1.1))
            vat = total - supply
            notes.append("부가세 10% 역산")

    if supply is not None and vat is None and total is not None and total != supply:
        vat = total - supply

    return _clean_num(qty), _clean_num(unit), _clean_num(supply), _clean_num(vat), _clean_num(total)


_AMOUNT_KEYS = ("qty", "unit_price", "supply", "vat", "total", "amount")


def finalize_item(
    raw: dict,
    source_file: str,
    source_type: str,
    default_date: Optional[dt.date],
    default_vendor: str,
    location: str,
    res: ParseResult,
    extra_notes: Optional[list[str]] = None,
) -> Optional[LineItem]:
    item_text = _clean_text(raw.get("item"))
    if not item_text:
        return None
    if not any(raw.get(k) is not None for k in _AMOUNT_KEYS):
        res.issues.append(
            Issue(source_file, "주의", location, f"'{item_text}' 항목에 금액 정보가 없어 건너뜁니다.")
        )
        return None
    notes: list[str] = list(extra_notes or [])
    qty, unit, supply, vat, total = resolve_amounts(raw, notes)
    if unit is None and qty not in (None, 0) and supply is not None:
        unit = round(supply / qty, 2)
        notes.append("단가 자동계산(공급가액÷수량)")
    date = raw.get("date") if isinstance(raw.get("date"), dt.date) else parse_date(raw.get("date"))
    if date is None:
        date = default_date
    vendor = clean_vendor(raw.get("vendor")) or default_vendor or ""
    unique_notes = list(dict.fromkeys(n for n in notes if n))
    item = LineItem(
        source_file=source_file,
        source_type=source_type,
        date=date,
        vendor=vendor,
        item=item_text,
        qty=qty,
        unit_price=unit,
        supply=supply,
        vat=vat,
        total=total,
        note="; ".join(unique_notes),
    )
    res.items.append(item)
    return item


def _capture_doc_totals(res: ParseResult, values: dict) -> None:
    for key in ("supply", "vat", "total"):
        v = values.get(key)
        if v is None and key == "total":
            v = values.get("amount")
        if v is not None and key not in res.doc_totals:
            res.doc_totals[key] = _clean_num(v)


# ---------------------------------------------------------------------------
# 표(셀 목록) 한 줄 → 품목
# ---------------------------------------------------------------------------


def _row_from_mapping(
    row,
    mapping: dict,
    source_file: str,
    source_type: str,
    doc_date: Optional[dt.date],
    doc_vendor: str,
    location: str,
    res: ParseResult,
) -> str:
    """표 한 줄을 품목으로 바꾼다. 반환: 'item' | 'summary' | 'header' | 'skip'."""
    cells = [_clean_cell(c) for c in (row or [])]
    if not any(cells):
        return "skip"

    hdr = _map_header_row(cells)
    if hdr and any(_map_header_cell(c) for c in cells) and sum(1 for c in cells if _map_header_cell(c)) >= 2:
        # 머리글이 반복된 줄
        if "item" in hdr or "qty" in hdr:
            return "header"

    def get(field: str) -> str:
        idx = mapping.get(field)
        if idx is None or idx >= len(cells):
            return ""
        return cells[idx]

    item_text = _clean_text(get("item"))
    amount_vals = {k: parse_number(get(k)) for k in ("qty", "unit_price", "supply", "vat", "total")}
    if "amount" in mapping:
        amount_vals["amount"] = parse_number(get("amount"))
    has_amount = any(v is not None for v in amount_vals.values())

    label_candidates = [c for c in cells if c and parse_number(c) is None and parse_date(c) is None]
    if any(_is_summary_label(c) for c in label_candidates) or (not item_text and has_amount):
        _capture_doc_totals(res, amount_vals)
        return "summary"

    if not item_text or not has_amount:
        return "skip"

    raw = {"item": item_text}
    if "date" in mapping:
        d = parse_date(get("date"))
        if d:
            raw["date"] = d
    if "vendor" in mapping:
        v = clean_vendor(get("vendor"))
        if v:
            raw["vendor"] = v
    raw.update({k: v for k, v in amount_vals.items() if v is not None})
    it_date = raw.get("date") or doc_date
    it_vendor = clean_vendor(raw.get("vendor")) or doc_vendor
    finalize_item(raw, source_file, source_type, it_date, it_vendor, location, res)
    return "item"


# ---------------------------------------------------------------------------
# 텍스트 줄 파서
# ---------------------------------------------------------------------------

_LINE_STATE_LABEL_RE = re.compile(
    r"^(거래처명|거래처|공급받는자|공급받는분|받는분|받는처|고객명|가맹점명|가맹점|상호|업체명|업체|공급자|판매자)"
    r"(?:\s*[:：]\s*|\s+)(.+)$"
)
_LINE_DATE_LABEL_RE = re.compile(
    r"^(작성일자|작성일|거래일자|거래일|날짜|일자|일시)(?:\s*[:：]\s*|\s+)(.+)$"
)
_RULE_LINE_RE = re.compile(r"^[\s\-=_*~─━═▬▭·.]+$")
_MUL_RE = re.compile(
    r"^(?P<item>.+?)\s+(?P<qty>\d[\d,]*)\s*(?:개|잔|박스|EA|매|장|권|세트)?\s*[×xX*]\s*"
    r"(?P<unit>[\d,]+)\s*원?\s*(?:=|→|:)\s*(?P<total>[\d,]+)\s*원?\s*$"
)


def _split_line_tokens(line: str) -> list[str]:
    s = line.strip()
    if "|" in s:
        raw = s.split("|")
    elif "\t" in s:
        raw = s.split("\t")
    else:
        raw = re.split(r"\s{2,}", s)
        if len([x for x in raw if x.strip()]) < 3:
            raw = s.split()
    return [x.strip() for x in raw if x.strip() not in ("", "|")]


def _has_currency_suffix(tok: str) -> bool:
    t = str(tok or "").replace(" ", "")
    return bool(re.search(r"(원|₩|원\)|\))$", t)) or t.startswith("₩") or t.startswith("\\")


def _amounts_from_tail(nums: list, raw_tokens: list[str]):
    """줄 끝 숫자 나열을 (수량, 단가, 공급가액, 부가세, 합계금액)으로 해석한다.

    규칙
        1개: 금액(공급가액=합계금액)
        2개: 수량, 단가 → 공급가액=수량×단가. 단, 두 번째 값에 '원'이 붙으면 '수량, 합계금액'
        3개: 수량, 단가, 금액 → 금액이 수량×단가와 같으면 공급가액, 1.1배면 부가세 포함 합계
        4개: 수량, 단가, (공급가액, 합계금액) 또는 (공급가액, 부가세)
        5개 이상: 뒤 5개를 (수량, 단가, 공급가액, 부가세, 합계금액)
    """
    n = len(nums)
    notes: list[str] = []
    if n == 1:
        return {"supply": nums[0], "total": nums[0]}, ["금액 1개만 있어 공급가액=합계금액으로 기록"]
    if n == 2:
        qty, b = nums[0], nums[1]
        if _has_currency_suffix(raw_tokens[1]):
            unit = round(b / qty, 2) if qty else None
            return {"qty": qty, "unit_price": unit, "supply": b, "total": b}, ["수량·금액만 있어 단가를 역산(금액=합계금액)"]
        supply = qty * b
        return {"qty": qty, "unit_price": b, "supply": supply, "total": supply}, ["수량·단가로 공급가액 자동계산"]
    if n == 3:
        qty, unit, a = nums[0], nums[1], nums[2]
        expected = qty * unit
        if expected > 0 and abs(a - expected * 1.1) <= max(1.0, abs(expected) * 0.011):
            supply = int(round(a / 1.1))
            return {"qty": qty, "unit_price": unit, "supply": supply, "vat": a - supply, "total": a}, ["세금 포함 금액으로 보고 공급가액·부가세 역산"]
        return {"qty": qty, "unit_price": unit, "supply": a, "total": a}, []
    if n == 4:
        qty, unit, a, b = nums[0], nums[1], nums[2], nums[3]
        if b >= a:
            return {"qty": qty, "unit_price": unit, "supply": a, "vat": b - a, "total": b}, []
        return {"qty": qty, "unit_price": unit, "supply": a, "vat": b, "total": a + b}, []
    qty, unit, supply, vat, total = nums[-5:]
    return {"qty": qty, "unit_price": unit, "supply": supply, "vat": vat, "total": total}, []


def _looks_like_company(tok: str) -> bool:
    return bool(re.search(r"(\(주\)|㈜|주식회사|유한회사|유한책임회사|\(유\)|\(합\))", str(tok or "")))


def _flush_pending(
    res: ParseResult,
    pending: dict,
    current_vendor: str,
    current_date: Optional[dt.date],
    location: str,
) -> None:
    if not pending:
        return
    data = pending.copy()
    pending.clear()
    if not data.get("item"):
        vals = {"supply": data.get("supply"), "vat": data.get("vat"), "total": data.get("total")}
        if vals["total"] is None and data.get("amount") is not None:
            vals["total"] = data.get("amount")
        _capture_doc_totals(res, vals)
        return
    raw = {k: v for k, v in data.items() if v is not None}
    finalize_item(raw, res.source_file, res.source_type, current_date, current_vendor, location, res)


def _parse_item_tokens(
    tokens: list[str],
    res: ParseResult,
    current_vendor: str,
    current_date: Optional[dt.date],
    location: str,
) -> Optional[LineItem]:
    if not tokens:
        return None
    line_date: Optional[dt.date] = None
    if len(tokens) >= 2 and _looks_like_date_token(tokens[0]):
        line_date = parse_date(tokens[0])
        tokens = tokens[1:]
    while tokens and _TIME_TOKEN_RE.fullmatch(tokens[0]):
        tokens = tokens[1:]
    if len(tokens) < 2:
        return None

    # 줄 끝에서 숫자 꼬리 모으기 (토큰이 최소 1개는 남도록)
    numeric_tokens: list[str] = []
    idx = len(tokens)
    while idx > 1:
        t = tokens[idx - 1]
        if _looks_like_date_token(t):
            break
        if parse_number(t) is None:
            break
        numeric_tokens.insert(0, t)
        idx -= 1
    if not numeric_tokens:
        return None

    item_tokens = [t for t in tokens[:idx] if t.strip()]
    if not item_tokens:
        return None

    # 품목명이 줄 끝에 숫자로 끝난 경우는 위 루프가 멈추지 않으므로 큰 문제 없음
    vendor_override = ""
    if not current_vendor and len(item_tokens) >= 2 and _looks_like_company(item_tokens[0]):
        vendor_override = clean_vendor(item_tokens[0])
        item_tokens = item_tokens[1:]

    item_text = _clean_text(" ".join(item_tokens))
    if current_vendor and item_text.startswith(current_vendor):
        item_text = item_text[len(current_vendor):].strip(" -:：")
    if not item_text:
        return None

    nums = [parse_number(t) for t in numeric_tokens]
    nums = [n for n in nums if n is not None]

    norm_label = re.sub(r"\s+", "", item_text)
    if _is_summary_label(norm_label):
        if len(nums) >= 3:
            _capture_doc_totals(res, {"supply": nums[-3], "vat": nums[-2], "total": nums[-1]})
        elif len(nums) == 1:
            if "공급가액" in norm_label:
                _capture_doc_totals(res, {"supply": nums[0]})
            elif "부가세" in norm_label or "세액" in norm_label:
                _capture_doc_totals(res, {"vat": nums[0]})
            else:
                _capture_doc_totals(res, {"total": nums[0]})
        return None
    if norm_label in ("거래명세서", "영수증", "세금계산서", "청구서", "계산서"):
        return None

    raw_amounts, notes = _amounts_from_tail(nums, numeric_tokens)
    raw = {"item": item_text}
    raw.update(raw_amounts)
    if line_date:
        raw["date"] = line_date
    if vendor_override:
        raw["vendor"] = vendor_override
    return finalize_item(
        raw,
        res.source_file,
        res.source_type,
        line_date or current_date,
        vendor_override or current_vendor,
        location,
        res,
        notes,
    )


def _parse_text_lines(text: str, res: ParseResult) -> None:
    current_vendor = res.doc_vendor or ""
    vendor_priority = 0
    current_date = res.doc_date
    pending: dict = {}
    col_map: Optional[dict] = None
    col_count = 0
    line_no = 0

    for raw_line in (text or "").splitlines():
        line_no += 1
        location = f"{line_no}행"
        stripped = raw_line.replace("\u00a0", " ").strip()
        if not stripped:
            _flush_pending(res, pending, current_vendor, current_date, location)
            continue
        if _RULE_LINE_RE.fullmatch(stripped) and ("-" in stripped or "=" in stripped or "─" in stripped or "_" in stripped or "*" in stripped):
            _flush_pending(res, pending, current_vendor, current_date, location)
            continue

        # 1) '키: 값'
        kv = _extract_kv(stripped)
        if kv:
            for key, val in kv:
                field = _KV_ALIASES_NORM.get(key)
                if field is None:
                    continue
                if field == "vendor":
                    v = clean_vendor(val)
                    pri = _KV_PRIORITY_NORM.get(key, 1)
                    if v and pri >= vendor_priority:
                        _flush_pending(res, pending, current_vendor, current_date, location)
                        current_vendor = v
                        vendor_priority = pri
                        if not res.doc_vendor:
                            res.doc_vendor = v
                    continue
                if field == "date":
                    d = parse_date(val)
                    if d:
                        _flush_pending(res, pending, current_vendor, current_date, location)
                        current_date = d
                        if res.doc_date is None:
                            res.doc_date = d
                    continue
                if field in ("_doc_supply", "_doc_vat", "doc_total"):
                    num = parse_number(val)
                    if num is None:
                        continue
                    if field == "doc_total" and pending.get("item") and pending.get("total") is None and pending.get("supply") is not None:
                        pending["total"] = num
                        continue
                    if pending.get("item"):
                        _flush_pending(res, pending, current_vendor, current_date, location)
                    target = {"_doc_supply": "supply", "_doc_vat": "vat", "doc_total": "total"}[field]
                    res.doc_totals.setdefault(target, _clean_num(num))
                    continue
                if field == "item":
                    item_val = _clean_text(val)
                    if not item_val:
                        continue
                    if pending.get("item"):
                        _flush_pending(res, pending, current_vendor, current_date, location)
                    pending["item"] = item_val
                    continue
                # 숫자 필드
                num = parse_number(val)
                if num is None:
                    continue
                if field == "total" and pending.get("item") and pending.get("total") is not None:
                    # 이미 합계가 있는 블록 뒤의 총계 — 문서 전체 합계로 본다
                    _flush_pending(res, pending, current_vendor, current_date, location)
                    res.doc_totals.setdefault("total", _clean_num(num))
                    continue
                pending[field] = _clean_num(num)
                # 품목 + 공급가액 + 부가세 + 합계가 모두 찼으면 그 항목은 완성
                if field == "total" and pending.get("item") and pending.get("supply") is not None and pending.get("vat") is not None:
                    _flush_pending(res, pending, current_vendor, current_date, location)
            continue

        # 2) 콜론 없는 라벨 줄: '거래처 (주)미래상사'
        m = _LINE_STATE_LABEL_RE.match(stripped)
        if m:
            v = clean_vendor(m.group(2))
            if v:
                pri = _VENDOR_PRIORITY.get(m.group(1), 1)
                _flush_pending(res, pending, current_vendor, current_date, location)
                if pri >= vendor_priority:
                    current_vendor = v
                    vendor_priority = pri
                    if not res.doc_vendor:
                        res.doc_vendor = v
            continue
        m = _LINE_DATE_LABEL_RE.match(stripped)
        if m:
            d = parse_date(m.group(2))
            if d:
                _flush_pending(res, pending, current_vendor, current_date, location)
                current_date = d
                if res.doc_date is None:
                    res.doc_date = d
            continue

        # 3) 날짜만 있는 줄
        d = _standalone_date(stripped)
        if d:
            _flush_pending(res, pending, current_vendor, current_date, location)
            current_date = d
            if res.doc_date is None:
                res.doc_date = d
            continue

        # 4) '수량 × 단가 = 금액' 한 줄
        mm = _MUL_RE.match(stripped)
        if mm:
            _flush_pending(res, pending, current_vendor, current_date, location)
            raw = {
                "item": _clean_text(mm.group("item")),
                "qty": parse_number(mm.group("qty")),
                "unit_price": parse_number(mm.group("unit")),
                "total": parse_number(mm.group("total")),
            }
            finalize_item(raw, res.source_file, res.source_type, current_date, current_vendor, location, res, ["수량×단가=금액 형식"])
            continue

        # 5) 구분선 표 / 숫자 꼬리 줄
        tokens = _split_line_tokens(stripped)
        if len(tokens) >= 2:
            hm = _map_header_row(tokens)
            if hm is not None:
                _flush_pending(res, pending, current_vendor, current_date, location)
                col_map = hm
                col_count = len(tokens)
                continue
        if col_map is not None and len(tokens) == col_count:
            _flush_pending(res, pending, current_vendor, current_date, location)
            _row_from_mapping(tokens, col_map, res.source_file, res.source_type, current_date, current_vendor, location, res)
            continue
        if len(tokens) >= 2:
            _flush_pending(res, pending, current_vendor, current_date, location)
            _parse_item_tokens(tokens, res, current_vendor, current_date, location)

    _flush_pending(res, pending, current_vendor, current_date, f"{line_no}행")


# ---------------------------------------------------------------------------
# 파일별 읽기
# ---------------------------------------------------------------------------


def decode_bytes(data: bytes) -> tuple[str, str]:
    for enc in ("utf-8-sig", "cp949", "euc-kr"):
        try:
            return data.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return data.decode("latin-1", errors="replace"), "latin-1"


def _page_text_from_words(page) -> str:
    """pdfplumber 페이지를 단어 위치(x좌표) 기준으로 줄 재구성. 열 사이 넓은 간격은 공백 2개."""
    try:
        words = page.extract_words(use_text_flow=False, keep_blank_chars=False, x_tolerance=2, y_tolerance=3)
    except Exception:
        words = []
    if not words:
        return ""
    lines: list[dict] = []
    for w in sorted(words, key=lambda w: (w.get("top", 0), w.get("x0", 0))):
        top = w.get("top", 0)
        for ln in lines:
            if abs(top - ln["top"]) <= 3:
                ln["words"].append(w)
                break
        else:
            lines.append({"top": top, "words": [w]})
    lines.sort(key=lambda l: l["top"])
    out: list[str] = []
    for ln in lines:
        ws = sorted(ln["words"], key=lambda w: (w.get("x0", 0), w.get("x1", 0)))
        if not ws:
            continue
        parts = [ws[0].get("text", "")]
        prev = ws[0]
        for w in ws[1:]:
            gap = w.get("x0", 0) - prev.get("x1", 0)
            if gap > 8:
                parts.append("  ")
            elif gap > 0.8:
                parts.append(" ")
            parts.append(w.get("text", ""))
            prev = w
        out.append("".join(parts).rstrip())
    return "\n".join(out)


def _extract_pdf(path: str):
    """(text, tables, page_count, has_images) 반환."""
    try:
        import pdfplumber  # type: ignore
    except Exception:
        pdfplumber = None

    if pdfplumber is not None:
        texts: list[str] = []
        default_tables: list = []
        has_images = False
        pages = 0
        with pdfplumber.open(path) as pdf:
            pages = len(pdf.pages)
            for page in pdf.pages:
                try:
                    if getattr(page, "images", None):
                        has_images = True
                except Exception:
                    pass
                t = _page_text_from_words(page)
                if not t.strip():
                    try:
                        t = page.extract_text() or ""
                    except Exception:
                        t = ""
                texts.append(t)
                try:
                    p_tables = page.extract_tables() or []
                except Exception:
                    p_tables = []
                default_tables.extend([tb for tb in p_tables if tb and len(tb) >= 2])
        # 칸이 그어진 표만 표로 읽는다. 구분선 없는 표는 글자 줄 파서가 처리한다.
        tables = default_tables if _tables_have_header(default_tables) else []
        return "\n".join(texts), tables, pages, has_images

    # pdfplumber가 없으면 pypdf로 글자만이라도 읽는다
    from pypdf import PdfReader  # type: ignore

    reader = PdfReader(path)
    texts = []
    has_images = False
    for page in reader.pages:
        try:
            texts.append(page.extract_text() or "")
        except Exception:
            texts.append("")
        try:
            if page.images:
                has_images = True
        except Exception:
            pass
    return "\n".join(texts), [], len(reader.pages), has_images


def _tables_have_header(tables) -> bool:
    for tb in tables or []:
        for row in tb[:8]:
            if _map_header_row(row):
                return True
    return False


def _find_table_header(table):
    for i, row in enumerate((table or [])[:8]):
        m = _map_header_row(row)
        if m:
            return i, m
    return -1, None


def _parse_pdf(path: str, res: ParseResult) -> None:
    text, tables, pages, has_images = _extract_pdf(path)
    res.page_count = pages
    res.text_chars = len(text.strip())
    if res.text_chars < 10:
        if pages == 0:
            res.issues.append(Issue(res.source_file, "오류", "파일", "페이지가 없는 빈 PDF입니다."))
        elif has_images:
            res.issues.append(
                Issue(
                    res.source_file,
                    "오류",
                    "파일",
                    "글자를 읽지 못했습니다. 스캔 이미지로 만든 PDF로 보입니다. 이 프로그램은 글자가 들어 있는 텍스트 PDF만 읽을 수 있습니다(이미지 스캔본은 OCR이 필요).",
                )
            )
        else:
            res.issues.append(
                Issue(res.source_file, "오류", "파일", "PDF에서 글자를 읽지 못했습니다. 글자가 없는 PDF(이미지·스캔본)일 수 있습니다.")
            )
        return

    doc_vendor, doc_date = extract_doc_meta(text)
    tv, td = _doc_meta_from_tables(tables)
    if not doc_vendor and tv:
        doc_vendor = tv
    if doc_date is None and td:
        doc_date = td
    res.doc_vendor = doc_vendor
    res.doc_date = doc_date

    for t_idx, table in enumerate(tables or [], 1):
        header_idx, mapping = _find_table_header(table)
        if mapping is None:
            continue
        for row in table[:header_idx]:
            v, d = _doc_meta_from_label_row(row)
            if v and not doc_vendor:
                doc_vendor = v
                res.doc_vendor = v
            if d and doc_date is None:
                doc_date = d
                res.doc_date = d
        for r_idx, row in enumerate(table[header_idx + 1:], start=header_idx + 2):
            loc = f"표 {t_idx} · {r_idx}행"
            _row_from_mapping(row, mapping, res.source_file, res.source_type, doc_date, doc_vendor, loc, res)

    if not res.items:
        # 표로 못 읽었으면 같은 글자를 줄 단위로 다시 시도
        _parse_text_lines(text, res)


def _doc_meta_from_tables(tables) -> tuple[str, Optional[dt.date]]:
    vendor = ""
    vendor_pri = 0
    date = None
    for tb in tables or []:
        for row in tb or []:
            v, d = _doc_meta_from_label_row(row)
            if v and not vendor:
                vendor = v
            if d and date is None:
                date = d
        # 헤더 위쪽 표에서 라벨/값이 세로로 놓인 경우
        for row in tb or []:
            cells = [_clean_cell(c) for c in row]
            non_empty = [c for c in cells if c]
            if len(non_empty) == 2:
                info = _state_label_field(non_empty[0])
                if info and info[0] == "vendor":
                    v = clean_vendor(non_empty[1])
                    if v and info[1] > vendor_pri:
                        vendor, vendor_pri = v, info[1]
                elif info and info[0] == "date" and date is None:
                    d = parse_date(non_empty[1])
                    if d:
                        date = d
    return vendor, date


def _parse_txt(path: str, res: ParseResult) -> None:
    with open(path, "rb") as f:
        data = f.read()
    text, _enc = decode_bytes(data)
    res.text_chars = len(text.strip())
    if not text.strip():
        res.issues.append(Issue(res.source_file, "오류", "파일", "TXT 파일이 비어 있습니다."))
        return
    dv, dd = extract_doc_meta(text)
    res.doc_vendor = dv
    res.doc_date = dd
    _parse_text_lines(text, res)


def _parse_csv(path: str, res: ParseResult) -> None:
    with open(path, "rb") as f:
        data = f.read()
    text, _enc = decode_bytes(data)
    res.text_chars = len(text.strip())
    if not text.strip():
        res.issues.append(Issue(res.source_file, "오류", "파일", "CSV 파일이 비어 있습니다."))
        return
    sample = "\n".join(text.splitlines()[:20])
    delim = ","
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delim = dialect.delimiter
    except csv.Error:
        counts = {d: sample.count(d) for d in (",", ";", "\t", "|")}
        best = max(counts.values())
        if best > 0:
            delim = max(counts, key=counts.get)
    try:
        rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    except csv.Error as exc:
        res.issues.append(Issue(res.source_file, "오류", "파일", f"CSV를 읽지 못했습니다: {exc}"))
        return

    header_idx = -1
    mapping = None
    for i, row in enumerate(rows[:10]):
        m = _map_header_row(row)
        if m:
            header_idx = i
            mapping = m
            break
    if mapping is None:
        res.issues.append(
            Issue(
                res.source_file,
                "오류",
                "파일",
                "CSV 첫 줄(또는 상위 10줄 안)에서 열 이름을 찾지 못했습니다. 날짜·거래처·품목·수량·단가·공급가액·부가세·합계금액 같은 열 이름을 넣어 주세요.",
            )
        )
        return

    doc_vendor = ""
    doc_date = None
    for row in rows[:header_idx]:
        v, d = _doc_meta_from_label_row(row)
        if v and not doc_vendor:
            doc_vendor = v
        if d and doc_date is None:
            doc_date = d
    res.doc_vendor = doc_vendor
    res.doc_date = doc_date

    for r_i, row in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        if not any(str(c).strip() for c in row):
            continue
        _row_from_mapping(row, mapping, res.source_file, res.source_type, doc_date, doc_vendor, f"{r_i}행", res)


# ---------------------------------------------------------------------------
# 검증 및 진입점
# ---------------------------------------------------------------------------

_FMT_INT = lambda v: f"{int(round(v)):,}" if isinstance(v, (int, float)) and float(v).is_integer() else f"{v:,}"


def validate_result(res: ParseResult) -> None:
    if not res.items:
        if not any(i.level == "오류" for i in res.issues):
            res.issues.append(
                Issue(res.source_file, "오류", "파일", "품목 행을 찾지 못했습니다. 지원하는 표·줄 형식과 맞는지 확인해 주세요.")
            )
        return

    missing_date = sum(1 for it in res.items if it.date is None)
    if missing_date:
        res.issues.append(Issue(res.source_file, "주의", "날짜", f"날짜를 찾지 못한 품목이 {missing_date}건 있습니다."))
    no_vendor = [it for it in res.items if not it.vendor]
    if no_vendor:
        for it in no_vendor:
            it.vendor = "(거래처 미확인)"
        res.issues.append(
            Issue(res.source_file, "주의", "거래처", f"거래처명을 찾지 못해 {len(no_vendor)}건을 '(거래처 미확인)'으로 기록했습니다.")
        )

    for idx, it in enumerate(res.items, 1):
        loc = f"품목 {idx} '{it.item}'"
        if it.qty is not None and it.unit_price is not None and it.supply is not None:
            expected = it.qty * it.unit_price
            tol = max(1.0, abs(it.supply) * 0.005)
            if abs(expected - it.supply) > tol:
                res.issues.append(
                    Issue(res.source_file, "주의", loc, f"수량×단가({_FMT_INT(expected)})와 공급가액({_FMT_INT(it.supply)})이 다릅니다.")
                )
        if it.supply is not None and it.vat is not None and it.total is not None:
            if abs(it.supply + it.vat - it.total) > 1:
                res.issues.append(
                    Issue(
                        res.source_file,
                        "주의",
                        loc,
                        f"공급가액+부가세({_FMT_INT(it.supply + it.vat)})와 합계금액({_FMT_INT(it.total)})이 다릅니다.",
                    )
                )
        if any(v is not None and v < 0 for v in (it.supply, it.vat, it.total)):
            res.issues.append(Issue(res.source_file, "주의", loc, "음수 금액이 있습니다(환불·반품 내역일 수 있으니 확인하세요)."))

    if res.doc_totals:
        sums = {
            "supply": sum(it.supply or 0 for it in res.items),
            "vat": sum(it.vat or 0 for it in res.items),
            "total": sum(it.total or 0 for it in res.items),
        }
        labels = {"supply": "공급가액", "vat": "부가세", "total": "합계금액"}
        for key in ("supply", "vat", "total"):
            dv = res.doc_totals.get(key)
            if dv is not None and abs(dv - sums[key]) > 1:
                res.issues.append(
                    Issue(
                        res.source_file,
                        "주의",
                        "문서 합계행",
                        f"문서에 적힌 {labels[key]} 합계({_FMT_INT(dv)})와 품목 합산({_FMT_INT(sums[key])})이 다릅니다.",
                    )
                )


def parse_file(path: str) -> ParseResult:
    """파일 하나를 파싱한다. 예외가 나도 Issue로 기록하고 결과를 돌려준다."""
    path = str(path)
    name = os.path.basename(path)
    ext = os.path.splitext(path)[1].lower()
    source_type = ext.lstrip(".").upper() if ext else "UNKNOWN"
    res = ParseResult(source_file=name, source_type=source_type)
    if not os.path.isfile(path):
        res.issues.append(Issue(name, "오류", "파일", f"파일을 찾을 수 없습니다: {path}"))
        return res
    try:
        if ext == ".pdf":
            _parse_pdf(path, res)
        elif ext == ".csv":
            _parse_csv(path, res)
        elif ext == ".txt":
            _parse_txt(path, res)
        else:
            res.issues.append(
                Issue(name, "오류", "파일", f"지원하지 않는 파일 형식({ext or '확장자 없음'})입니다. PDF·CSV·TXT만 지원합니다.")
            )
            return res
    except Exception as exc:  # noqa: BLE001
        res.issues.append(Issue(name, "오류", "파일", f"파일을 읽는 중 문제가 생겼습니다: {type(exc).__name__}: {exc}"))
        return res
    validate_result(res)
    return res
