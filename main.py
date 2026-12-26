#!/usr/bin/env python3
"""거래명세서·영수증 PDF → 엑셀 정리기 실행 파일.

사용법
    python main.py                              # 화면(GUI) 열기
    python main.py --cli 파일1.pdf 파일2.csv -o 결과.xlsx   # 명령줄(CLI)
    python main.py 파일1.pdf -o 결과.xlsx        # 파일 경로를 주면 명령줄로 실행

종료 코드(CLI): 0 = 품목 1건 이상 정리, 3 = 엑셀은 만들었지만 품목 0건, 1 = 저장 실패, 2 = 입력 오류
"""
from __future__ import annotations

import argparse
import os
import sys

from invoice2excel import __app_name__, __version__


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="invoice-to-excel",
        description=f"{__app_name__} v{__version__} — PDF·CSV·TXT 거래명세서/영수증을 엑셀(.xlsx)로 정리합니다. 100% 로컬 처리.",
        epilog="예: python main.py --cli samples/sample_01_table.pdf samples/sample_04_csv.csv -o 결과.xlsx",
    )
    p.add_argument("files", nargs="*", help="정리할 PDF/CSV/TXT 파일 경로 (여러 개 가능)")
    p.add_argument("--cli", action="store_true", help="화면 없이 명령줄로 실행")
    p.add_argument("-o", "--output", default=None, help="결과 엑셀(.xlsx) 저장 경로")
    p.add_argument("-q", "--quiet", action="store_true", help="파일별 진행 메시지 숨기기")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def run_cli(args) -> int:
    if sys.stdout is None:  # --windowed exe로 CLI를 부를 때
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")

    from invoice2excel.core import ConversionError, convert_files, default_output_path

    if not args.files:
        print("파일 경로가 필요합니다. 예: python main.py --cli samples/sample_01_table.pdf -o 결과.xlsx", file=sys.stderr)
        return 2

    output = args.output or default_output_path(args.files[0])

    def progress(idx: int, total: int, path: str) -> None:
        if args.quiet:
            return
        print(f"[{idx}/{total}] {os.path.basename(path)}", flush=True)

    try:
        result = convert_files(args.files, output, progress=progress)
    except ConversionError as exc:
        print(f"오류: {exc}", file=sys.stderr)
        return 1

    print()
    print("■ 정리 결과")
    for line in result.summary_lines():
        print("  " + line)
    if result.issues:
        print()
        print("■ 확인 필요 항목 (자세한 내용은 '파싱_오류_확인' 시트)")
        for issue in result.issues[:20]:
            print(f"  [{issue.level}] {issue.source_file} / {issue.location}: {issue.message}")
        if len(result.issues) > 20:
            print(f"  … 외 {len(result.issues) - 20}건")
    print()
    print(f"완료: {result.output_path}")
    return 0 if result.items else 3


def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.cli or args.files or args.output:
        return run_cli(args)
    from invoice2excel.gui import run_gui

    return run_gui()


if __name__ == "__main__":
    sys.exit(main())
