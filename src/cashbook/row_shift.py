"""Move every row from `start` downward by `delta` rows (up when negative).

Used for the sections below 입.출금내역 (단기대여금, 출금예정, 차입금 ...): the block above
them grows or shrinks with the day's entries. Cell values and styles, formulas (all
references into the moved area, anywhere on the sheet), merged cells and row heights /
hidden flags move together.
"""

from __future__ import annotations

import re

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.merge import MergedCellRange
from openpyxl.worksheet.worksheet import Worksheet

_CELL_REF = re.compile(r"(?<![A-Za-z_])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(])")


def _shift_reference(ref: str, start: int, delta: int) -> str:
    if "!" in ref:  # another sheet: rows there do not move
        return ref

    def shift(match: re.Match) -> str:
        row = int(match.group(4))
        if row >= start:
            row += delta
        return f"{match.group(1)}{match.group(2)}{match.group(3)}{row}"

    return _CELL_REF.sub(shift, ref)


def shift_formula(formula: str, start: int, delta: int) -> str:
    """Rewrite references to rows >= start in an '=...' formula."""
    tokenizer = Tokenizer(formula)
    out = ["="]
    for token in tokenizer.items:
        if token.type == Token.OPERAND and token.subtype == Token.RANGE:
            out.append(_shift_reference(token.value, start, delta))
        else:
            out.append(token.value)
    return "".join(out)


def shift_rows(ws: Worksheet, start: int, delta: int) -> None:
    if delta == 0 or start > ws.max_row:
        return
    last_row, last_col = ws.max_row, ws.max_column

    # 1. Formulas anywhere on the sheet that point into the moved area.
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = shift_formula(cell.value, start, delta)

    # 2. Merged ranges in the moved area (re-added without re-formatting their borders).
    moved_merges = [m for m in ws.merged_cells.ranges if m.min_row >= start]
    for merged in moved_merges:
        ws.merged_cells.remove(merged)

    # 3. Row heights / hidden flags.
    dims = {
        r: (d.height, d.hidden, d.outlineLevel)
        for r, d in list(ws.row_dimensions.items())
        if r >= start
    }
    for r in dims:
        del ws.row_dimensions[r]

    # 4. Cells (value + style) themselves.
    ws.move_range(CellRange(min_col=1, min_row=start, max_col=last_col, max_row=last_row).coord,
                  rows=delta, translate=False)

    for merged in moved_merges:
        coord = CellRange(merged.coord)
        coord.shift(row_shift=delta)
        ws.merged_cells.add(MergedCellRange(ws, coord.coord))
    for r, (height, hidden, outline) in dims.items():
        dim = ws.row_dimensions[r + delta]
        dim.height, dim.hidden, dim.outlineLevel = height, hidden, outline
