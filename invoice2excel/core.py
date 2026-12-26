"""여러 파일을 한 번에 파싱하고 엑셀로 정리하는 공통 처리부(GUI·CLI 공용)."""
from __future__ import annotations

import datetime as dt
import os
import time
from dataclasses import dataclass, field
from typing import Callable, Iterable, Optional

from .excel_report import write_report
from .parser import Issue, LineItem, ParseResult, SUPPORTED_EXTENSIONS, parse_file


class ConversionError(Exception):
    """결과 파일을 쓸 수 없을 때 등 사용자에게 그대로 보여 줄 오류."""


@dataclass
class ConversionResult:
    output_path: str
    items: list[LineItem] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)
    file_results: list[ParseResult] = field(default_factory=list)
    elapsed_sec: float = 0.0

    @property
    def files_total(self) -> int:
        return len(self.file_results)

    @property
    def files_ok(self) -> int:
        return sum(1 for r in self.file_results if r.items)

    @property
    def files_failed(self) -> int:
        return sum(1 for r in self.file_results if not r.items)

    @property
    def error_count(self) -> int:
        return sum(1 for i in self.issues if i.level == "오류")

    @property
    def warning_count(self) -> int:
        return sum(1 for i in self.issues if i.level == "주의")

    def summary_lines(self) -> list[str]:
        lines = [
            f"처리한 파일: {self.files_total}개 (정상 {self.files_ok}개, 문제 {self.files_failed}개)",
            f"정리한 품목: {len(self.items)}건",
            f"확인 필요: 오류 {self.error_count}건, 주의 {self.warning_count}건",
            f"결과 파일: {self.output_path}",
        ]
        return lines


def default_output_path(first_file: Optional[str] = None) -> str:
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    name = f"거래명세서_정리_{stamp}.xlsx"
    if first_file:
        base = os.path.dirname(os.path.abspath(first_file))
        if os.path.isdir(base):
            return os.path.join(base, name)
    return os.path.join(os.getcwd(), name)


def _dedupe_paths(files: Iterable[str]) -> list[str]:
    seen = set()
    out = []
    for f in files:
        key = os.path.normcase(os.path.abspath(str(f)))
        if key in seen:
            continue
        seen.add(key)
        out.append(str(f))
    return out


def convert_files(
    files: Iterable[str],
    output_path: Optional[str] = None,
    progress: Optional[Callable[[int, int, str], None]] = None,
) -> ConversionResult:
    """파일 목록을 파싱해 엑셀 리포트를 만들고 ConversionResult를 돌려준다."""
    started = time.time()
    paths = _dedupe_paths(files or [])
    if not paths:
        raise ConversionError("정리할 파일이 없습니다. PDF·CSV·TXT 파일을 먼저 추가해 주세요.")

    if output_path is None:
        output_path = default_output_path(paths[0])
    output_path = os.path.abspath(output_path)
    parent = os.path.dirname(output_path)
    if parent and not os.path.isdir(parent):
        try:
            os.makedirs(parent, exist_ok=True)
        except OSError as exc:
            raise ConversionError(f"저장 폴더를 만들지 못했습니다: {parent}\n{exc}") from exc

    result = ConversionResult(output_path=output_path)
    combined: list[tuple[int, LineItem]] = []
    order = 0
    total = len(paths)
    for idx, path in enumerate(paths, 1):
        if progress:
            progress(idx, total, path)
        fr = parse_file(path)
        result.file_results.append(fr)
        result.issues.extend(fr.issues)
        for it in fr.items:
            combined.append((order, it))
            order += 1

    # 날짜순 → 같은 날짜면 출처 파일명 순 → 원래 순서
    combined.sort(
        key=lambda pair: (
            pair[1].date is None,
            pair[1].date or dt.date.max,
            pair[1].source_file,
            pair[0],
        )
    )
    result.items = [it for _o, it in combined]

    try:
        write_report(output_path, result.items, result.issues)
    except PermissionError as exc:
        raise ConversionError(
            f"결과 파일을 쓸 수 없습니다. 같은 이름의 엑셀이 열려 있으면 닫고 다시 시도해 주세요.\n{output_path}"
        ) from exc
    except OSError as exc:
        raise ConversionError(f"결과 파일을 저장하지 못했습니다: {exc}") from exc

    result.elapsed_sec = time.time() - started
    return result


def describe_file_filter() -> list[tuple[str, str]]:
    exts = " ".join(f"*{e}" for e in SUPPORTED_EXTENSIONS)
    return [("거래명세서 파일 (PDF·CSV·TXT)", exts), ("PDF 파일", "*.pdf"), ("CSV 파일", "*.csv"), ("TXT 파일", "*.txt"), ("모든 파일", "*.*")]
