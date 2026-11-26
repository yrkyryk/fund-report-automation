"""Parse Wehago voucher print-outs (.xls / .xlsx) into structured vouchers."""

from __future__ import annotations

import datetime as dt
import math
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Sequence

from .accounts import BANK_NAMES

Row = Sequence[Any]

DATE_RE = re.compile(r"(\d{4})년(\d{1,2})월(\d{1,2})일")
NO_RE = re.compile(r"^No\.\s*(\S+)", re.IGNORECASE)
# '우리(123456)---' or a Wehago account nickname such as '하나.12345_사업A'.
BANK_REF_RE = re.compile(r"^\s*([가-힣A-Za-z]+)\s*(?:\(\s*(\d{3,})\s*\)|[._\- ]\s*(\d{3,}))")

DEFAULT_DEBIT_COL = 4
DEFAULT_CREDIT_COL = 5
# Wehago prints this in the 합계 cell when a voucher spills onto the next page.
CONTINUED_MARK = "다음장으로이어짐"


class VoucherError(ValueError):
    """Raised when a voucher file cannot be parsed or fails validation."""


@dataclass(frozen=True)
class VoucherLine:
    account: str
    summary: str
    detail: str
    debit: int
    credit: int


@dataclass(frozen=True)
class Voucher:
    number: str
    kind: str
    date: dt.date
    lines: tuple[VoucherLine, ...]


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _compact(value: Any) -> str:
    return re.sub(r"\s+", "", _text(value))


def _cell(row: Row, idx: int) -> Any:
    return row[idx] if idx < len(row) else None


def _amount(value: Any) -> int:
    if value is None or _text(value) == "":
        return 0
    try:
        number = float(str(value).replace(",", ""))
    except ValueError as exc:
        raise VoucherError(f"금액을 숫자로 읽을 수 없습니다: {value!r}") from exc
    if not math.isfinite(number) or not number.is_integer():
        raise VoucherError(f"금액이 원 단위 정수가 아닙니다: {value!r}")
    # Minus amounts are kept with their sign: Wehago prints refunds and corrections
    # as a minus on the same side. The balance and 합계 checks use the signed sums.
    return int(number)


def parse_bank_ref(text: str) -> tuple[str, str] | None:
    """'우리(123456)-----' or '하나.12345_사업A' -> (bank, digits); anything else -> None.

    Only known bank names count, so partner names like '우리 설비' are not taken for
    an account.
    """
    match = BANK_REF_RE.match(text or "")
    if not match or match.group(1) not in BANK_NAMES:
        return None
    return match.group(1), match.group(2) or match.group(3)


def read_rows(path: Path | str) -> list[list[Any]]:
    """Read the first sheet of a voucher file as a list of row value lists."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".xls":
        import xlrd

        sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
        return [sheet.row_values(r) for r in range(sheet.nrows)]
    if suffix in (".xlsx", ".xlsm"):
        import openpyxl

        wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        try:
            return [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
        finally:
            wb.close()
    raise VoucherError(f"지원하지 않는 전표 파일 형식입니다: {path.name}")


@dataclass
class _Draft:
    kind: str = ""
    date: dt.date | None = None
    lines: list[dict] | None = None
    totals: tuple[int, int] | None = None
    debit_col: int = DEFAULT_DEBIT_COL
    credit_col: int = DEFAULT_CREDIT_COL
    in_body: bool = False
    has_amount_cols: bool = False
    page_continues: bool = False  # 합계 said '다음장으로 이어짐'
    continued_no: str | None = None  # number of the voucher awaiting its next page


def _find_amount_cols(row: Row) -> tuple[int, int] | None:
    debit = credit = None
    for idx, value in enumerate(row):
        compact = _compact(value)
        if compact == "차변":
            debit = idx
        elif compact == "대변":
            credit = idx
    if debit is None or credit is None:
        return None
    return debit, credit


def _finalize(draft: _Draft, number: str) -> Voucher:
    label = f"전표 No. {number}"
    if draft.date is None:
        raise VoucherError(f"{label}: 일자를 찾을 수 없습니다.")
    if not draft.lines:
        raise VoucherError(f"{label}: 계정 라인이 없습니다.")
    lines = tuple(VoucherLine(**ln) for ln in draft.lines)
    debit_sum = sum(ln.debit for ln in lines)
    credit_sum = sum(ln.credit for ln in lines)
    if debit_sum != credit_sum:
        raise VoucherError(
            f"{label}: 차변({debit_sum:,})과 대변({credit_sum:,})이 일치하지 않습니다."
        )
    if draft.totals is not None and draft.totals != (debit_sum, credit_sum):
        raise VoucherError(
            f"{label}: 합계 행({draft.totals[0]:,}/{draft.totals[1]:,})과 "
            f"라인 합계({debit_sum:,}/{credit_sum:,})가 다릅니다."
        )
    return Voucher(number=number, kind=draft.kind, date=draft.date, lines=lines)


def _handle_body_row(draft: _Draft, row: Row) -> None:
    first = _compact(_cell(row, 0))
    if first == "합계":
        total_cells = (_cell(row, draft.debit_col), _cell(row, draft.credit_col))
        if any(_compact(v) == CONTINUED_MARK for v in total_cells):
            draft.page_continues = True
            draft.in_body = False
            return
        draft.totals = (
            _amount(_cell(row, draft.debit_col)),
            _amount(_cell(row, draft.credit_col)),
        )
        draft.in_body = False
        return
    cols = _find_amount_cols(row)
    if cols:
        draft.debit_col, draft.credit_col = cols
        draft.has_amount_cols = True
        return
    if not draft.has_amount_cols and any(_text(v) for v in row):
        raise VoucherError(
            "전표에서 '차변'/'대변' 머리글을 찾을 수 없습니다. "
            "지원하지 않는 전표 양식(입금/출금전표 등)인지 확인하세요."
        )
    debit = _amount(_cell(row, draft.debit_col))
    credit = _amount(_cell(row, draft.credit_col))
    if not first and (debit or credit):
        raise VoucherError(
            f"계정과목이 비어 있는 행에 금액({debit or credit:,})이 있습니다. 전표 양식을 확인하세요."
        )
    if first:
        draft.lines.append(
            {
                "account": _text(_cell(row, 0)),
                "summary": _text(_cell(row, 2)),
                "detail": "",
                "debit": debit,
                "credit": credit,
            }
        )
        return
    detail = _text(_cell(row, 3))
    if detail and draft.lines and not draft.lines[-1]["detail"]:
        draft.lines[-1]["detail"] = detail


def parse_vouchers(rows: Sequence[Row]) -> list[Voucher]:
    """Parse voucher blocks. Each block ends with a 'No. n' row."""
    vouchers: list[Voucher] = []
    draft = _Draft()
    for row in rows:
        first = _compact(_cell(row, 0))
        no_match = NO_RE.match(_text(_cell(row, 0)))
        if no_match:
            number = no_match.group(1)
            if draft.continued_no is not None and draft.continued_no != number:
                raise VoucherError(
                    f"전표 No. {draft.continued_no}가 다음 장으로 이어진다고 되어 있는데, "
                    f"다음 장의 번호가 No. {number}입니다."
                )
            if draft.page_continues:
                # Keep collecting lines: the next page carries on the same voucher.
                draft.page_continues = False
                draft.continued_no = number
                continue
            vouchers.append(_finalize(draft, number))
            draft = _Draft()
            continue
        if draft.in_body:
            _handle_body_row(draft, row)
            continue
        if first == "(" and _compact(_cell(row, 1)):
            draft.kind = _compact(_cell(row, 1))
        elif first.startswith("일자"):
            if not re.search(r"\d", first):
                continue  # blank form (Wehago may print an empty page at the end)
            match = DATE_RE.search(first)
            if not match:
                raise VoucherError(f"전표 일자 형식을 읽을 수 없습니다: {_text(row[0])}")
            date = dt.date(*(int(g) for g in match.groups()))
            if draft.continued_no is not None and draft.date not in (None, date):
                raise VoucherError(
                    f"전표 No. {draft.continued_no}의 이어지는 장 일자({date})가 "
                    f"앞 장 일자({draft.date})와 다릅니다."
                )
            draft.date = date
        elif first == "계정과목":
            draft.in_body = True
            if draft.continued_no is None:
                draft.lines = []
            cols = _find_amount_cols(row)
            if cols:
                draft.debit_col, draft.credit_col = cols
                draft.has_amount_cols = True
    if draft.continued_no is not None or draft.page_continues:
        raise VoucherError(
            f"전표 No. {draft.continued_no or '?'}가 다음 장으로 이어진다고 되어 있지만 "
            "다음 장이 없습니다. 전표를 전체 페이지로 다시 내려받으세요."
        )
    # A complete but empty form (합계 row printed with no amounts), unlike a truncated file.
    is_blank_form = not draft.lines and draft.date is None and draft.totals == (0, 0)
    if draft.lines is not None and not is_blank_form:
        raise VoucherError("마지막 전표에 'No.' 행이 없습니다. 파일이 잘렸는지 확인하세요.")
    if not vouchers:
        raise VoucherError("전표를 하나도 찾지 못했습니다. 위하고 전표 출력 파일인지 확인하세요.")
    return vouchers
