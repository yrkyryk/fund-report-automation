"""End-to-end pipeline: voucher + previous fund report -> new fund report."""

from __future__ import annotations

import datetime as dt
import io
import itertools
from dataclasses import dataclass
from pathlib import Path
from typing import BinaryIO, Sequence

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .accounts import Account, validate_sumif_keys
from .entries import CashEntry, extract_cash_entries, is_bank_line
from .formula_eval import FormulaError, SheetEvaluator
from .report import (
    COL_CLOSE,
    ReportLayout,
    detect_layout,
    read_accounts,
    read_report_date,
    ReportError,
    rebuild_detail,
    write_account_rows,
)
from .first_sheet import cached_cell_values, first_sheet_package
from .sheets import add_day_sheet
from .voucher import Voucher, parse_vouchers, read_rows

OUTPUT_SUFFIX = "일일자금일보"


class GenerateError(ValueError):
    """Raised when the report cannot be generated or fails verification."""


@dataclass(frozen=True)
class GenerateResult:
    output_path: Path
    report_date: dt.date
    entries: tuple[CashEntry, ...]
    layout: ReportLayout
    summary: tuple[str, ...]


def _won(amount: int) -> str:
    return f"{amount:,}원"


def _single_date(vouchers: Sequence[Voucher]) -> dt.date:
    dates = sorted({v.date for v in vouchers})
    if len(dates) != 1:
        joined = ", ".join(d.isoformat() for d in dates)
        raise GenerateError(f"전표 파일에 여러 날짜가 섞여 있습니다: {joined}")
    return dates[0]


def _previous_closing(
    ws: Worksheet, package: bytes, accounts: Sequence[Account]
) -> dict[int, int]:
    """Closing balance per account row: Excel cached value first, else evaluate."""
    close_col = get_column_letter(COL_CLOSE)
    by_coord = cached_cell_values(package, [f"{close_col}{a.row}" for a in accounts])
    cached = {a.row: by_coord[f"{close_col}{a.row}"] for a in accounts}
    evaluator = SheetEvaluator(ws)
    closing = {}
    for account in accounts:
        value = cached.get(account.row)
        if value is None:
            try:
                value = evaluator.value(f"I{account.row}")
            except FormulaError as exc:
                raise GenerateError(
                    f"전일 자금일보 I{account.row} 금일잔액을 계산할 수 없습니다 ({exc}). "
                    "엑셀에서 파일을 한 번 열어 저장한 뒤 다시 실행하세요."
                ) from exc
        if not isinstance(value, (int, float)):
            value = 0 if value in (None, "") else _raise_not_number(account, value)
        closing[account.row] = int(round(value))
    return closing


def _raise_not_number(account: Account, value: object) -> int:
    raise GenerateError(f"전일 자금일보 I{account.row} 금일잔액이 숫자가 아닙니다: {value!r}")


def _verify(
    ws: Worksheet,
    layout: ReportLayout,
    vouchers: Sequence[Voucher],
    entries: Sequence[CashEntry],
    opening: dict[int, int],
) -> list[str]:
    ev = SheetEvaluator(ws)
    bank_debit = sum(ln.debit for v in vouchers for ln in v.lines if is_bank_line(ln))
    bank_credit = sum(ln.credit for v in vouchers for ln in v.lines if is_bank_line(ln))
    total_in = sum(e.amount for e in entries if e.direction == "in")
    total_out = sum(e.amount for e in entries if e.direction == "out")
    sub, tot = layout.subtotal_row, layout.total_row
    checks = [
        ("전표 보통예금 차변 = 입금 합계", bank_debit, total_in),
        ("전표 보통예금 대변 = 출금 합계", bank_credit, total_out),
        ("입.출금내역 입금 합계", total_in, ev.value(f"G{tot}")),
        ("입.출금내역 출금 합계", total_out, ev.value(f"H{tot}")),
        ("자금현황 입금 소계", total_in, ev.value(f"G{sub}")),
        ("자금현황 출금 소계", total_out, ev.value(f"H{sub}")),
        ("금일잔액 소계", sum(opening.values()) + total_in - total_out, ev.value(f"I{sub}")),
    ]
    for row, start in opening.items():
        delta = sum(
            e.amount if e.direction == "in" else -e.amount for e in entries if e.account.row == row
        )
        checks.append((f"{row}행 금일잔액", start + delta, ev.value(f"I{row}")))
    failures = [f"{name}: 기대 {exp:,} / 실제 {act}" for name, exp, act in checks if exp != act]
    if failures:
        raise GenerateError("검증 실패로 저장하지 않았습니다.\n" + "\n".join(failures))
    return [f"검증 통과: 합계·계좌별 잔액 {len(checks)}개 항목 일치"]


def _reserve_output(out_dir: Path, date: dt.date) -> tuple[Path, BinaryIO]:
    """Create the output file exclusively so an existing report is never overwritten."""
    base = f"{date:%Y.%m.%d}.{OUTPUT_SUFFIX}"
    for n in itertools.count(1):
        path = out_dir / (f"{base}.xlsx" if n == 1 else f"{base}_{n}.xlsx")
        try:
            return path, open(path, "xb")
        except FileExistsError:
            continue
    raise AssertionError("unreachable")


def _summary_lines(
    date: dt.date, vouchers: Sequence[Voucher], entries: Sequence[CashEntry],
    opening: dict[int, int],
) -> list[str]:
    ins = [e for e in entries if e.direction == "in"]
    outs = [e for e in entries if e.direction == "out"]
    lines = [
        f"기준일자: {date:%Y-%m-%d}",
        f"전표 {len(vouchers)}건 중 보통예금 포함 {len({e.voucher_no for e in entries})}건",
        f"입금 {len(ins)}건 {_won(sum(e.amount for e in ins))}",
        f"출금 {len(outs)}건 {_won(sum(e.amount for e in outs))}",
        "계좌별 변동:",
    ]
    by_account: dict[int, list[CashEntry]] = {}
    for e in entries:
        by_account.setdefault(e.account.row, []).append(e)
    for row, items in sorted(by_account.items()):
        acc = items[0].account
        plus = sum(e.amount for e in items if e.direction == "in")
        minus = sum(e.amount for e in items if e.direction == "out")
        lines.append(
            f"  {acc.label} {acc.number}: {opening[row]:,} + {plus:,} - {minus:,}"
            f" = {opening[row] + plus - minus:,}"
        )
    return lines


def generate_report(
    voucher_path: Path | str,
    prev_report_path: Path | str,
    out_dir: Path | str | None = None,
    allow_same_date: bool = False,
) -> GenerateResult:
    voucher_path, prev_path = Path(voucher_path), Path(prev_report_path)
    out_dir = Path(out_dir) if out_dir else prev_path.parent
    vouchers = parse_vouchers(read_rows(voucher_path))
    date = _single_date(vouchers)

    # The newest day is the first sheet (one sheet per day in the real workbook).
    # Only that sheet is read; the other sheets are never parsed.
    package = first_sheet_package(prev_path)
    wb = openpyxl.load_workbook(io.BytesIO(package))
    prev_ws = wb.worksheets[0]
    try:
        layout = detect_layout(prev_ws)
    except ReportError as exc:
        raise ReportError(
            f"첫 번째 시트('{prev_ws.title}')가 자금일보 양식이 아닙니다. "
            f"전일 자금일보 시트를 맨 앞으로 옮긴 뒤 다시 실행하세요. ({exc})"
        ) from exc
    prev_date = read_report_date(prev_ws, layout)
    if date < prev_date or (date == prev_date and not allow_same_date):
        raise GenerateError(
            f"전표 일자({date})가 전일 자금일보 기준일자({prev_date}) 이후가 아닙니다. "
            "전일 자금일보 파일을 올바르게 선택했는지 확인하세요."
        )
    accounts = read_accounts(prev_ws, layout)
    validate_sumif_keys(accounts)
    entries = extract_cash_entries(vouchers, accounts)
    opening = _previous_closing(prev_ws, package, accounts)

    # The output file holds only the new day's sheet; the master workbook is untouched.
    ws = add_day_sheet(wb, prev_ws, f"{date:%m%d}")
    wb.remove(prev_ws)
    ws[layout.date_cell].value = dt.datetime(date.year, date.month, date.day)
    new_layout = rebuild_detail(ws, layout, entries)
    write_account_rows(ws, new_layout, accounts, opening)
    summary = _summary_lines(date, vouchers, entries, opening)
    summary += _verify(ws, new_layout, vouchers, entries, opening)

    buffer = io.BytesIO()
    wb.save(buffer)  # serialize fully before touching the target folder
    out_dir.mkdir(parents=True, exist_ok=True)
    path, handle = _reserve_output(out_dir, date)
    try:
        with handle:
            handle.write(buffer.getvalue())
    except BaseException:
        path.unlink(missing_ok=True)
        raise
    summary.append(f"저장: {path}")
    return GenerateResult(
        output_path=path,
        report_date=date,
        entries=tuple(entries),
        layout=new_layout,
        summary=tuple(summary),
    )
