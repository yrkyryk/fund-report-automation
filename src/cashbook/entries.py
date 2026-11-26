"""Turn vouchers into bank deposit/withdrawal entries for the fund report."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Literal, Sequence

from .accounts import Account, AccountMatchError, match_account
from .voucher import Voucher, VoucherLine, parse_bank_ref

BANK_ACCOUNT_NAME = "보통예금"
TRANSFER_LABEL = "보통예금(계좌이체)"

Direction = Literal["in", "out"]


class EntryError(ValueError):
    """Raised when bank lines cannot be mapped to report accounts."""


@dataclass(frozen=True)
class CashEntry:
    voucher_no: str
    account: Account
    direction: Direction
    amount: int
    partner: str
    summary: str
    counter_account: str


def is_bank_line(line: VoucherLine) -> bool:
    return re.sub(r"\s+", "", line.account) == BANK_ACCOUNT_NAME


def _first_plus_count(names: Sequence[str], unit: str) -> str:
    """['a', 'b', 'a', 'c'] -> 'a 외 2<unit>'; a single distinct name is shown as is."""
    unique = list(dict.fromkeys(names))
    return unique[0] if len(unique) == 1 else f"{unique[0]} 외 {len(unique) - 1}{unit}"


def _counter_account(others: Sequence[VoucherLine]) -> str:
    names = [ln.account for ln in others if not is_bank_line(ln)]
    if not names:
        return TRANSFER_LABEL
    return _first_plus_count(names, "건")


def _partner(line: VoucherLine, others: Sequence[VoucherLine]) -> str:
    details = [
        other.detail.strip()
        for other in others
        if not is_bank_line(other)
        and other.detail.strip()
        and parse_bank_ref(other.detail) is None
    ]
    return _first_plus_count(details, "곳") if details else line.summary


def _entry_for(voucher: Voucher, index: int, account: Account) -> CashEntry:
    line = voucher.lines[index]
    others = [ln for i, ln in enumerate(voucher.lines) if i != index]
    if line.debit and line.credit:
        raise EntryError(f"전표 No. {voucher.number}: 보통예금 한 줄에 차변·대변이 모두 있습니다.")
    return CashEntry(
        voucher_no=voucher.number,
        account=account,
        direction="in" if line.debit else "out",
        amount=line.debit or line.credit,
        partner=_partner(line, others),
        summary=line.summary,
        counter_account=_counter_account(others),
    )


def extract_cash_entries(
    vouchers: Sequence[Voucher], accounts: Sequence[Account]
) -> list[CashEntry]:
    """Extract 보통예금 lines (debit = 입금, credit = 출금). Collects all errors."""
    entries: list[CashEntry] = []
    errors: list[str] = []
    for voucher in vouchers:
        for index, line in enumerate(voucher.lines):
            if not is_bank_line(line) or not (line.debit or line.credit):
                continue
            label = f"전표 No. {voucher.number}"
            ref = parse_bank_ref(line.detail)
            if ref is None:
                errors.append(f"{label}: 보통예금 계좌 표시를 읽을 수 없습니다 ('{line.detail}').")
                continue
            try:
                account = match_account(accounts, *ref)
                entries.append(_entry_for(voucher, index, account))
            except (AccountMatchError, EntryError) as exc:
                errors.append(f"{label}: {exc}")
    if errors:
        raise EntryError("\n".join(errors))
    return entries
