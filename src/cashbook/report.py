"""Read and rewrite the daily fund report (자금일보) worksheet."""

from __future__ import annotations

import datetime as dt
import re
from copy import copy
from dataclasses import dataclass
from typing import Any, Sequence

from openpyxl.styles import Border, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.styles.cell_style import StyleArray
from openpyxl.worksheet.worksheet import Worksheet

from .accounts import Account, extract_bank
from .entries import CashEntry
from .row_shift import shift_rows

COL_BANK_GROUP, COL_BANK_NAME, COL_NUMBER = 2, 3, 4
COL_OPEN, COL_IN, COL_OUT, COL_CLOSE = 6, 7, 8, 9
COL_PARTNER, COL_SUMMARY, COL_COUNTER, COL_NOTE = 2, 4, 5, 9
LAST_STYLED_COL = 14  # N
# Like the original form: entries, then one blank row closing each side.
BLANK_ROWS_PER_SIDE = 1
# Column groups of the 입.출금내역 form: 구분(B:C), 적요, 계정과목, 빈 열, 입금, 출금, 비고(I:L)
LINE_GROUPS = ((2, 3), (4, 4), (5, 5), (6, 6), (7, 7), (8, 8), (9, 12))
TOTAL_LABEL = "합    계"
KEEP_COLS = 26  # Z; the report uses up to R


class ReportError(ValueError):
    """Raised when the fund report does not have the expected layout."""


@dataclass(frozen=True)
class ReportLayout:
    date_cell: str
    first_account_row: int
    subtotal_row: int
    detail_header_row: int
    first_slot: int
    in_last_row: int
    total_row: int

    @property
    def last_account_row(self) -> int:
        return self.subtotal_row - 1

    @property
    def spacer_row(self) -> int:
        return self.total_row + 1


def _compact(value: Any) -> str:
    return re.sub(r"\s+", "", "" if value is None else str(value))


def _find_row(ws: Worksheet, col: int, predicate, start: int = 1) -> int | None:
    for row in range(start, ws.max_row + 1):
        if predicate(_compact(ws.cell(row, col).value)):
            return row
    return None


def detect_layout(ws: Worksheet) -> ReportLayout:
    """Locate the report blocks by their header texts."""
    date_row = _find_row(ws, 3, lambda t: t.startswith("(기준일자"))
    header = _find_row(ws, COL_NUMBER, lambda t: t == "계좌번호")
    if date_row is None or header is None:
        raise ReportError("자금일보에서 '기준일자' 또는 '계좌번호' 머리글을 찾을 수 없습니다.")
    subtotal = _find_row(ws, COL_BANK_GROUP, lambda t: t == "소계", header + 1)
    detail_header = _find_row(ws, COL_PARTNER, lambda t: t.startswith("구분(거래처"), header + 1)
    if subtotal is None or detail_header is None:
        raise ReportError("자금일보에서 '소계' 또는 '구분(거래처명)' 행을 찾을 수 없습니다.")
    total = next(
        (
            r
            for r in range(detail_header + 1, ws.max_row + 1)
            if str(ws.cell(r, COL_IN).value or "").upper().startswith("=SUM(")
        ),
        None,
    )
    if total is None:
        raise ReportError("입.출금내역의 합계 행(=SUM 수식)을 찾을 수 없습니다.")
    for col in "FGHI":
        expected = f"=SUM({col}{header + 1}:{col}{subtotal - 1})"
        actual = _compact(ws[f"{col}{subtotal}"].value).upper().replace("$", "")
        if actual != expected:
            raise ReportError(
                f"소계 {col}{subtotal} 수식이 '{expected}'가 아닙니다 (현재 '{actual}'). "
                "계좌 목록 중간에 소계 행이 있으면 지원하지 않습니다."
            )
    first_slot = detail_header + 1
    in_last = next(
        (
            r
            for r in range(first_slot, total - 1)
            if ws.cell(r, COL_IN).border.bottom.style == "thin"
        ),
        first_slot + (total - first_slot) // 2,
    )
    return ReportLayout(
        date_cell=f"D{date_row}",
        first_account_row=header + 1,
        subtotal_row=subtotal,
        detail_header_row=detail_header,
        first_slot=first_slot,
        in_last_row=in_last,
        total_row=total,
    )


def read_report_date(ws: Worksheet, layout: ReportLayout) -> dt.date:
    value = ws[layout.date_cell].value
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    raise ReportError(f"기준일자({layout.date_cell}) 값이 날짜가 아닙니다: {value!r}")


def read_accounts(ws: Worksheet, layout: ReportLayout) -> list[Account]:
    accounts = []
    for row in range(layout.first_account_row, layout.subtotal_row):
        number = ws.cell(row, COL_NUMBER).value
        if number is None or not str(number).strip():
            continue
        if isinstance(number, float) and number.is_integer():
            number = int(number)
        group = str(ws.cell(row, COL_BANK_GROUP).value or "").strip()
        name = str(ws.cell(row, COL_BANK_NAME).value or "").strip()
        bank = extract_bank(name) or extract_bank(group)
        if bank is None:
            raise ReportError(f"자금일보 {row}행의 은행명을 알 수 없습니다: '{group} {name}'")
        label = " ".join(t for t in (group, name) if t)
        accounts.append(Account(row=row, bank=bank, label=label, number=str(number).strip()))
    return accounts


def _snapshot(ws: Worksheet, row: int) -> tuple[float | None, list[StyleArray]]:
    styles = [copy(ws.cell(row, c)._style) for c in range(1, LAST_STYLED_COL + 1)]
    return ws.row_dimensions[row].height, styles


def _apply(ws: Worksheet, row: int, snap: tuple[float | None, list[StyleArray]]) -> None:
    height, styles = snap
    ws.row_dimensions[row].height = height
    for col, style in enumerate(styles, start=1):
        ws.cell(row, col)._style = copy(style)


def _clear_rows(ws: Worksheet, first: int, last: int) -> None:
    for merged in list(ws.merged_cells.ranges):
        if merged.max_row >= first and merged.min_row <= last:
            ws.unmerge_cells(str(merged))
    for row in range(first, last + 1):
        ws.row_dimensions[row].height = None
        ws.row_dimensions[row].hidden = False  # the form hides unused slots; data must show
        for col in range(1, LAST_STYLED_COL + 1):
            cell = ws.cell(row, col)
            cell.value = None
            cell._style = StyleArray()


def _write_entry(ws: Worksheet, row: int, entry: CashEntry) -> None:
    ws.cell(row, COL_PARTNER).value = entry.partner
    ws.cell(row, COL_SUMMARY).value = entry.summary
    ws.cell(row, COL_COUNTER).value = entry.counter_account
    amount_col = COL_IN if entry.direction == "in" else COL_OUT
    ws.cell(row, amount_col).value = entry.amount
    # SUMIF key: must equal the account row's D cell exactly.
    ws.cell(row, COL_NOTE).value = ws.cell(entry.account.row, COL_NUMBER).value


def _merge_detail_row(ws: Worksheet, row: int) -> None:
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
    ws.merge_cells(start_row=row, start_column=9, end_row=row, end_column=12)


def _apply_line_pattern(ws: Worksheet, row: int, side_end: bool) -> None:
    """Original form's lines: dotted between rows, solid at the end of each side,
    solid column dividers, and a medium box around the 입금/출금 columns."""
    bottom = Side(style="thin" if side_end else "hair")
    for first_col, last_col in LINE_GROUPS:
        merged = first_col != last_col
        if last_col == COL_OUT:
            right = Side(style="medium")
        elif merged:  # 구분(B:C), 비고(I:L, also the table's right edge)
            right = Side(style="thin")
        else:  # single columns: the next column's left line divides them
            right = Side()
        for col in range(first_col, last_col + 1):
            left = Side()
            if col == first_col:
                left = Side(style="medium" if col == COL_IN else "thin")
            # Excel draws a merged cell's right edge from its first cell, other readers
            # from its last cell, so every cell of a merged group carries it.
            # Lines inside a merged range are not drawn.
            ws.cell(row, col).border = Border(left=left, right=right, bottom=bottom)


def _close_right_edge(ws: Worksheet, row: int, clear_fill: bool) -> None:
    """Draw the table's right edge on the first visible column after 비고.

    The form hides column M; Excel does not draw a right line that sits against a
    hidden column, so the next visible column (N) carries it as its left line.
    Inside the 입.출금내역 rows the marker colours of M/N are cleared as well.
    """
    note_end = LINE_GROUPS[-1][1]
    first_visible = next(
        (
            col
            for col in range(note_end + 1, LAST_STYLED_COL + 1)
            if not ws.column_dimensions[get_column_letter(col)].hidden
        ),
        None,
    )
    for col in range(note_end + 1, LAST_STYLED_COL + 1):
        cell = ws.cell(row, col)
        if clear_fill:
            cell.fill = PatternFill(fill_type=None)
        cell.border = Border(left=Side(style="thin")) if col == first_visible else Border()


def rebuild_detail(
    ws: Worksheet, layout: ReportLayout, entries: Sequence[CashEntry]
) -> ReportLayout:
    """Rewrite the 입.출금내역 block and return the new layout."""
    ins = [e for e in entries if e.direction == "in"]
    outs = [e for e in entries if e.direction == "out"]
    first = layout.first_slot
    snaps = {
        "in": _snapshot(ws, first),
        "in_last": _snapshot(ws, layout.in_last_row),
        "out": _snapshot(ws, layout.in_last_row + 1),
        "out_last": _snapshot(ws, layout.total_row - 1),
        "total": _snapshot(ws, layout.total_row),
        "spacer": _snapshot(ws, layout.spacer_row),
    }
    in_last = first + len(ins) + BLANK_ROWS_PER_SIDE - 1
    out_last = in_last + len(outs) + BLANK_ROWS_PER_SIDE
    total = out_last + 1
    # Clear the old block, then move the sections below it (3. 단기대여금 ...) by the
    # change in size so the new block fits exactly above them.
    _clear_rows(ws, first, layout.spacer_row)
    shift_rows(ws, layout.spacer_row + 1, total - layout.total_row)

    for offset, row in enumerate(range(first, in_last + 1)):
        _apply(ws, row, snaps["in_last" if row == in_last else "in"])
        _merge_detail_row(ws, row)
        _apply_line_pattern(ws, row, side_end=row == in_last)
        _close_right_edge(ws, row, clear_fill=True)
        if offset < len(ins):
            _write_entry(ws, row, ins[offset])
    for offset, row in enumerate(range(in_last + 1, out_last + 1)):
        _apply(ws, row, snaps["out_last" if row == out_last else "out"])
        _merge_detail_row(ws, row)
        _apply_line_pattern(ws, row, side_end=row == out_last)
        _close_right_edge(ws, row, clear_fill=True)
        if offset < len(outs):
            _write_entry(ws, row, outs[offset])

    _apply(ws, total, snaps["total"])
    ws.merge_cells(start_row=total, start_column=2, end_row=total, end_column=6)
    ws.merge_cells(start_row=total, start_column=9, end_row=total, end_column=12)
    ws.cell(total, 2).value = TOTAL_LABEL
    _close_right_edge(ws, total, clear_fill=False)
    _close_right_edge(ws, layout.detail_header_row, clear_fill=False)
    ws.cell(total, COL_IN).value = f"=SUM(G{first}:G{out_last})"
    ws.cell(total, COL_OUT).value = f"=SUM(H{first}:H{out_last})"
    _apply(ws, total + 1, snaps["spacer"])
    ws.print_area = f"B1:N{total + 1}"
    return ReportLayout(
        date_cell=layout.date_cell,
        first_account_row=layout.first_account_row,
        subtotal_row=layout.subtotal_row,
        detail_header_row=layout.detail_header_row,
        first_slot=first,
        in_last_row=in_last,
        total_row=total,
    )


def write_account_rows(
    ws: Worksheet,
    layout: ReportLayout,
    accounts: Sequence[Account],
    opening: dict[int, int],
) -> None:
    """Opening balance = previous closing; 입금/출금 = SUMIF over the detail block."""
    first, last = layout.first_slot, layout.total_row - 1
    for account in accounts:
        r = account.row
        ws.cell(r, COL_OPEN).value = opening[r]
        ws.cell(r, COL_IN).value = f"=SUMIF($I${first}:$I${last},$D{r},G${first}:G${last})"
        ws.cell(r, COL_OUT).value = f"=SUMIF($I${first}:$I${last},$D{r},H${first}:H${last})"
        ws.cell(r, COL_CLOSE).value = f"=F{r}+G{r}-H{r}"
