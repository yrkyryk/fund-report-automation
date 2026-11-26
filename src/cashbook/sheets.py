"""Copy the previous day's sheet into a new day's sheet.

The newest day is the first sheet of the master workbook. Its copy becomes the new
day's sheet; the output file holds only that sheet (see generate.py).
"""

from __future__ import annotations

from copy import copy

from openpyxl.cell.cell import MergedCell
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.merge import MergedCellRange
from openpyxl.worksheet.worksheet import Worksheet

from .report import KEEP_COLS


def unique_sheet_title(wb: Workbook, base: str) -> str:
    """'1106', or '1106 (2)' if a sheet with that name already exists."""
    title, n = base, 1
    while title in wb.sheetnames:
        n += 1
        title = f"{base} ({n})"
    return title


def _copy_cells(src: Worksheet, dst: Worksheet) -> None:
    # Skip value-less cells right of the used area (the form carries ~1.5M of them).
    for (row, col), cell in src._cells.items():
        if col > KEEP_COLS and cell.value is None:
            continue
        target = dst.cell(row, col)
        if not isinstance(cell, MergedCell):
            target.value = cell.value
            if cell.hyperlink:
                target.hyperlink = copy(cell.hyperlink)
            if cell.comment:
                target.comment = copy(cell.comment)
        if cell.has_style:
            target._style = copy(cell._style)


def _copy_sheet_settings(src: Worksheet, dst: Worksheet) -> None:
    for attr in ("row_dimensions", "column_dimensions"):
        for key, dim in getattr(src, attr).items():
            new_dim = copy(dim)
            new_dim.worksheet = dst
            getattr(dst, attr)[key] = new_dim
    for merged in src.merged_cells.ranges:
        dst.merged_cells.add(MergedCellRange(dst, CellRange(merged.coord).coord))
    dst.sheet_format = copy(src.sheet_format)
    dst.sheet_properties = copy(src.sheet_properties)
    dst.page_margins = copy(src.page_margins)
    dst.page_setup = copy(src.page_setup)
    dst.print_options = copy(src.print_options)
    dst.views = copy(src.views)
    dst.views.sheetView = [copy(v) for v in src.views.sheetView]


def add_day_sheet(wb: Workbook, src: Worksheet, title: str) -> Worksheet:
    """Copy `src` as a new first sheet named `title` and make it the selected sheet."""
    dst = wb.create_sheet(unique_sheet_title(wb, title), index=0)
    _copy_cells(src, dst)
    _copy_sheet_settings(src, dst)
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws is dst
    wb.active = 0
    return dst
