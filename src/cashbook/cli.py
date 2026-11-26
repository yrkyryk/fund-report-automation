"""Command-line entry: python -m cashbook <voucher> <previous report> [--out DIR]."""

from __future__ import annotations

import argparse
import sys

from .generate import generate_report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="위하고 전표로 일일자금일보 생성")
    parser.add_argument("voucher", help="위하고 전표 엑셀(.xls/.xlsx)")
    parser.add_argument("previous", help="전일 자금일보(.xlsx)")
    parser.add_argument("--out", help="저장 폴더 (기본: 전일 자금일보 폴더)")
    args = parser.parse_args(argv)
    try:
        result = generate_report(args.voucher, args.previous, args.out)
    except ValueError as exc:
        _emit(sys.stderr, f"오류: {exc}")
        return 1
    _emit(sys.stdout, "\n".join(result.summary))
    return 0


def _emit(stream, text: str) -> None:
    # A windowed (no-console) exe has no stdout/stderr.
    if stream is not None:
        stream.write(text + "\n")
