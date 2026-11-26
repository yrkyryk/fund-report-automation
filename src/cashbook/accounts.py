"""Bank account master (read from the fund report) and voucher-to-account matching."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Sequence

BANK_NAMES = (
    "우리", "기업", "국민", "하나", "신한", "농협", "산업", "수협", "씨티", "SC",
    "대구", "부산", "경남", "광주", "전북", "제주", "우체국", "새마을", "신협",
    "카카오", "케이", "토스",
)


class AccountMatchError(ValueError):
    """Raised when a voucher bank reference maps to zero or many accounts."""


@dataclass(frozen=True)
class Account:
    row: int
    bank: str
    label: str
    number: str

    @property
    def digits(self) -> str:
        return re.sub(r"\D", "", self.number)


def extract_bank(text: str) -> str | None:
    """Return the bank name appearing earliest in text."""
    hits = [(text.find(name), name) for name in BANK_NAMES if name in text]
    return min(hits)[1] if hits else None


def match_account(accounts: Sequence[Account], bank: str, code: str) -> Account:
    """Match by bank name and trailing account-number digits."""
    code_digits = re.sub(r"\D", "", code)
    found = [a for a in accounts if a.bank == bank and a.digits.endswith(code_digits)]
    if not found:
        raise AccountMatchError(
            f"자금일보에서 '{bank}({code})' 계좌를 찾을 수 없습니다. "
            "자금일보 계좌 목록에 해당 계좌를 추가하세요."
        )
    if len(found) > 1:
        rows = ", ".join(f"{a.number}(행 {a.row})" for a in found)
        raise AccountMatchError(
            f"'{bank}({code})'에 해당하는 계좌가 2개 이상입니다: {rows}"
        )
    return found[0]


_DATE_LIKE = re.compile(r"^\d{1,4}[-/.]\d{1,2}([-/.]\d{1,4})?$")


def validate_sumif_keys(accounts: Sequence[Account]) -> None:
    """Reject account numbers Excel's SUMIF would not match by plain equality.

    SUMIF treats * ? ~ as wildcards, a leading = < > as an operator, coerces
    numeric/date-like text, and compares case-insensitively.
    """
    problems, seen = [], {}
    for acc in accounts:
        key = acc.number
        if any(ch in key for ch in "*?~") or key.startswith(("=", "<", ">")):
            problems.append(f"{acc.row}행 계좌번호 '{key}'에 특수문자(* ? ~ = < >)가 있습니다.")
        elif re.fullmatch(r"[\d.]+", key) or _DATE_LIKE.match(key):
            problems.append(
                f"{acc.row}행 계좌번호 '{key}'가 숫자/날짜로 해석될 수 있습니다. "
                "하이픈(-)을 포함한 문자로 입력하세요."
            )
        folded = key.casefold()
        if folded in seen:
            problems.append(f"{seen[folded]}행과 {acc.row}행의 계좌번호가 같습니다: '{key}'")
        seen.setdefault(folded, acc.row)
    if problems:
        raise AccountMatchError("\n".join(problems))
