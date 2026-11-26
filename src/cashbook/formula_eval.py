"""Minimal formula evaluator for the fund report.

Supports numbers, string literals, cell refs, ranges, + - * /, parentheses,
SUM and SUMIF. Used to compute balances when a workbook has no cached values
(e.g. a file written by this program and never opened in Excel).
"""

from __future__ import annotations

import re
from typing import Any

from openpyxl.utils import range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

TOKEN_RE = re.compile(
    r"\s*(?:"
    r"(?P<num>\d+(?:\.\d+)?)"
    r"|(?P<str>\"[^\"]*\")"
    r"|(?P<range>\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)"
    r"|(?P<ref>\$?[A-Z]{1,3}\$?\d+)"
    r"|(?P<func>[A-Z]+)\("
    r"|(?P<op>[-+*/(),])"
    r")"
)


class FormulaError(ValueError):
    """Raised for unsupported or invalid formulas."""


def _tokenize(formula: str) -> list[tuple[str, str]]:
    tokens, pos = [], 0
    text = formula.strip()
    while pos < len(text):
        match = TOKEN_RE.match(text, pos)
        if not match or match.end() == pos:
            raise FormulaError(f"지원하지 않는 수식입니다: ={formula}")
        kind = match.lastgroup
        tokens.append((kind, match.group(kind)))
        pos = match.end()
    return tokens


def _num(value: Any) -> float:
    """Value inside SUM/SUMIF ranges: Excel ignores text and blanks."""
    if value is None or isinstance(value, str):
        return 0
    return value


def _arith(value: Any) -> float:
    """Operand of + - * /: text is a #VALUE! error in Excel."""
    if value is None or value == "":
        return 0
    if isinstance(value, str):
        raise FormulaError(f"문자열을 계산할 수 없습니다: {value!r}")
    return value


class SheetEvaluator:
    def __init__(self, ws: Worksheet) -> None:
        self._ws = ws
        self._cache: dict[str, Any] = {}
        self._active: set[str] = set()

    def value(self, coord: str) -> Any:
        coord = coord.replace("$", "")
        if coord in self._cache:
            return self._cache[coord]
        if coord in self._active:
            raise FormulaError(f"순환 참조입니다: {coord}")
        raw = self._ws[coord].value
        if isinstance(raw, str) and raw.startswith("="):
            self._active.add(coord)
            try:
                result = _Parser(self, _tokenize(raw[1:])).parse()
            finally:
                self._active.discard(coord)
        else:
            result = raw
        self._cache[coord] = result
        return result

    def range_values(self, ref: str) -> list[Any]:
        min_col, min_row, max_col, max_row = range_boundaries(ref.replace("$", ""))
        ws = self._ws
        return [
            self.value(ws.cell(r, c).coordinate)
            for r in range(min_row, max_row + 1)
            for c in range(min_col, max_col + 1)
        ]


class _Parser:
    def __init__(self, ev: SheetEvaluator, tokens: list[tuple[str, str]]) -> None:
        self._ev = ev
        self._tokens = tokens
        self._pos = 0

    def _peek(self) -> tuple[str, str] | None:
        return self._tokens[self._pos] if self._pos < len(self._tokens) else None

    def _take(self) -> tuple[str, str]:
        token = self._peek()
        if token is None:
            raise FormulaError("수식이 예기치 않게 끝났습니다.")
        self._pos += 1
        return token

    def _expect(self, op: str) -> None:
        if self._take() != ("op", op):
            raise FormulaError(f"'{op}'가 필요합니다.")

    def parse(self) -> Any:
        result = self._expr()
        if self._peek() is not None:
            raise FormulaError(f"해석할 수 없는 토큰: {self._peek()[1]}")
        return result

    def _expr(self) -> Any:
        left = self._term()
        while self._peek() in (("op", "+"), ("op", "-")):
            op = self._take()[1]
            right = self._term()
            left = _arith(left) + _arith(right) if op == "+" else _arith(left) - _arith(right)
        return left

    def _term(self) -> Any:
        left = self._unary()
        while self._peek() in (("op", "*"), ("op", "/")):
            op = self._take()[1]
            right = self._unary()
            if op == "*":
                left = _arith(left) * _arith(right)
            elif _arith(right) == 0:
                raise FormulaError("0으로 나눌 수 없습니다 (#DIV/0!).")
            else:
                left = _arith(left) / _arith(right)
        return left

    def _unary(self) -> Any:
        if self._peek() == ("op", "-"):
            self._take()
            return -_arith(self._unary())
        if self._peek() == ("op", "+"):
            self._take()
            return _arith(self._unary())
        return self._atom()

    def _atom(self) -> Any:
        kind, text = self._take()
        if kind == "num":
            number = float(text)
            return int(number) if number.is_integer() else number
        if kind == "str":
            return text[1:-1]
        if kind == "ref":
            return self._ev.value(text)
        if kind == "func":
            return self._call(text)
        if (kind, text) == ("op", "("):
            result = self._expr()
            self._expect(")")
            return result
        raise FormulaError(f"해석할 수 없는 토큰: {text}")

    def _arg(self) -> Any:
        token = self._peek()
        if token and token[0] == "range":
            self._take()
            return self._ev.range_values(token[1])
        return self._expr()

    def _args(self) -> list[Any]:
        args = []
        if self._peek() != ("op", ")"):
            args.append(self._arg())
            while self._peek() == ("op", ","):
                self._take()
                args.append(self._arg())
        self._expect(")")
        return args

    def _call(self, name: str) -> Any:
        args = self._args()
        if name == "SUM":
            total = 0
            for arg in args:
                values = arg if isinstance(arg, list) else [arg]
                total += sum(_num(v) for v in values)
            return total
        if name == "SUMIF" and len(args) == 3:
            keys, criteria, values = args
            if not isinstance(keys, list) or not isinstance(values, list):
                raise FormulaError("SUMIF 범위가 올바르지 않습니다.")
            target = "" if criteria is None else str(criteria)
            return sum(_num(v) for k, v in zip(keys, values) if str(k or "") == target)
        raise FormulaError(f"지원하지 않는 함수입니다: {name}")


__all__ = ["FormulaError", "SheetEvaluator"]
