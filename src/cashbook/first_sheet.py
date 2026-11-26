"""Read only the first sheet of a (possibly very large) fund-report workbook.

The real workbook keeps one sheet per day plus pivot/summary sheets (22MB, 13 sheets,
~4 minutes for openpyxl to load in full). Only the first sheet (the newest day) is
needed, so an in-memory package holding just that sheet and the shared parts it uses
(styles, shared strings, theme) is built from the zip, and only that is parsed.
"""

from __future__ import annotations

import io
import posixpath
import re
import zipfile
from pathlib import Path

from .report import KEEP_COLS, ReportError

_REL_RE = re.compile(r"<Relationship\b[^>]*/>")
_SHARED_PART_TYPES = ("styles", "sharedStrings", "theme")
# Not needed to build the new day's sheet (only cells are copied). A pivot table also
# needs the workbook-level pivot cache list, which the package does not carry.
_SKIPPED_REL_TYPES = ("pivotTable",)


def _attr(tag: str, name: str) -> str | None:
    match = re.search(rf'\b{re.escape(name)}="([^"]*)"', tag)
    return match.group(1) if match else None


def _rels_path(part: str) -> str:
    folder, name = posixpath.split(part)
    return posixpath.join(folder, "_rels", f"{name}.rels")


def _resolve(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def _workbook_part(src: zipfile.ZipFile) -> str:
    for tag in _REL_RE.findall(src.read("_rels/.rels").decode("utf-8")):
        if (_attr(tag, "Type") or "").endswith("/officeDocument"):
            return _resolve("", _attr(tag, "Target") or "xl/workbook.xml")
    return "xl/workbook.xml"


def _first_sheet_workbook_xml(wb_xml: str, first_tag: str) -> str:
    xml = re.sub(r"<sheets>.*?</sheets>", lambda _: f"<sheets>{first_tag}</sheets>", wb_xml, flags=re.S)

    def own_names(match: re.Match) -> str:
        names = [
            name
            for name in re.findall(r"<definedName\b[^>]*>.*?</definedName>", match.group(0), flags=re.S)
            if 'localSheetId="0"' in name
        ]
        return f"<definedNames>{''.join(names)}</definedNames>" if names else ""

    xml = re.sub(r"<definedNames>.*?</definedNames>", own_names, xml, flags=re.S)
    xml = re.sub(r"<(pivotCaches|externalReferences)>.*?</\1>", "", xml, flags=re.S)
    return re.sub(r'\b(activeTab|firstSheet)="\d+"', r'\1="0"', xml)


_EMPTY_CELL_RE = re.compile(r'<c r="([A-Z]{1,3})\d+"[^>]*?(?:/>|></c>)')


def _column_index(letters: str) -> int:
    index = 0
    for ch in letters:
        index = index * 26 + ord(ch) - 64
    return index


def _drop_empty_cells_beyond(sheet_xml: str, keep_cols: int = KEEP_COLS) -> str:
    """Remove value-less cells right of `keep_cols` (hand-made sheets carry ~790k of them,
    formatted up to column WVU), so openpyxl does not spend ~25s parsing them."""
    return _EMPTY_CELL_RE.sub(
        lambda m: "" if _column_index(m.group(1)) > keep_cols else m.group(0), sheet_xml
    )


def _is_skipped(tag: str) -> bool:
    return (_attr(tag, "Type") or "").rsplit("/", 1)[-1] in _SKIPPED_REL_TYPES


def _without_skipped(rels_xml: str) -> str:
    return _REL_RE.sub(lambda m: "" if _is_skipped(m.group(0)) else m.group(0), rels_xml)


def _reachable_parts(src: zipfile.ZipFile, start: str, names: set[str]) -> set[str]:
    """`start` plus every internal part reachable through .rels files (drawings, images...)."""
    found, stack = set(), [start]
    while stack:
        part = stack.pop()
        if part in found or part not in names:
            continue
        found.add(part)
        rels = _rels_path(part)
        if rels not in names:
            continue
        found.add(rels)
        for tag in _REL_RE.findall(src.read(rels).decode("utf-8")):
            if _is_skipped(tag):
                continue
            if _attr(tag, "TargetMode") != "External" and _attr(tag, "Target"):
                stack.append(_resolve(part, _attr(tag, "Target")))
    return found


def first_sheet_package(path: Path | str) -> bytes:
    """Return an .xlsx (as bytes) that contains only the first sheet of `path`."""
    with zipfile.ZipFile(path) as src:
        names = set(src.namelist())
        wb_part = _workbook_part(src)
        wb_xml = src.read(wb_part).decode("utf-8")
        sheet_tags = re.findall(r"<sheet\b[^>]*?/>", wb_xml)
        if not sheet_tags:
            raise ReportError("자금일보 파일에서 시트를 찾을 수 없습니다.")
        first_tag = sheet_tags[0]
        first_rid = _attr(first_tag, "r:id")

        wb_rels_part = _rels_path(wb_part)
        rels_xml = src.read(wb_rels_part).decode("utf-8")
        kept_rels, sheet_part = [], None
        for tag in _REL_RE.findall(rels_xml):
            rel_type = (_attr(tag, "Type") or "").rsplit("/", 1)[-1]
            if _attr(tag, "Id") == first_rid:
                sheet_part = _resolve(wb_part, _attr(tag, "Target") or "")
                kept_rels.append(tag)
            elif rel_type in _SHARED_PART_TYPES:
                kept_rels.append(tag)
        if sheet_part is None or sheet_part not in names:
            raise ReportError("자금일보 파일의 첫 번째 시트를 읽을 수 없습니다.")

        keep = {"[Content_Types].xml", "_rels/.rels", wb_part, wb_rels_part}
        keep |= {n for n in names if n.startswith("docProps/")}
        for tag in kept_rels:
            keep |= _reachable_parts(src, _resolve(wb_part, _attr(tag, "Target") or ""), names)

        replaced = {
            name: _without_skipped(src.read(name).decode("utf-8"))
            for name in keep & names
            if name.endswith(".rels")
        }
        replaced |= {
            sheet_part: _drop_empty_cells_beyond(src.read(sheet_part).decode("utf-8")),
            wb_part: _first_sheet_workbook_xml(wb_xml, first_tag),
            wb_rels_part: re.sub(
                r"(<Relationships\b[^>]*>).*(</Relationships>)",
                lambda m: m.group(1) + "".join(kept_rels) + m.group(2),
                rels_xml,
                flags=re.S,
            ),
            "[Content_Types].xml": re.sub(
                r'<Override PartName="/([^"]+)"[^>]*/>',
                lambda m: m.group(0) if m.group(1) in keep else "",
                src.read("[Content_Types].xml").decode("utf-8"),
            ),
        }
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_STORED) as dst:
            for name in sorted(keep & names, key=lambda n: n != "[Content_Types].xml"):
                data = replaced[name].encode("utf-8") if name in replaced else src.read(name)
                dst.writestr(name, data)
        return buffer.getvalue()


def _first_sheet_part(src: zipfile.ZipFile) -> str:
    wb_part = _workbook_part(src)
    first_tag = re.search(r"<sheet\b[^>]*?/>", src.read(wb_part).decode("utf-8"))
    if first_tag is None:
        raise ReportError("자금일보 파일에서 시트를 찾을 수 없습니다.")
    first_rid = _attr(first_tag.group(0), "r:id")
    for tag in _REL_RE.findall(src.read(_rels_path(wb_part)).decode("utf-8")):
        if _attr(tag, "Id") == first_rid:
            return _resolve(wb_part, _attr(tag, "Target") or "")
    raise ReportError("자금일보 파일의 첫 번째 시트를 읽을 수 없습니다.")


def _number(text: str) -> int | float:
    value = float(text)
    return int(value) if value.is_integer() else value


def cached_cell_values(package: bytes, coords: list[str]) -> dict[str, int | float | None]:
    """Numbers Excel last computed for `coords` of the first sheet (None if absent).

    Read straight from the sheet XML, so the workbook (and its styles) is not parsed a
    second time. Text, error and boolean cells give None.
    """
    with zipfile.ZipFile(io.BytesIO(package)) as src:
        xml = src.read(_first_sheet_part(src)).decode("utf-8")
    values: dict[str, int | float | None] = {}
    for coord in coords:
        cell = re.search(rf'<c\b(?=[^>]*\br="{coord}")([^>]*?)(?:/>|>(.*?)</c>)', xml, flags=re.S)
        value = None
        if cell and cell.group(2) and _attr(cell.group(1), "t") in (None, "n"):
            raw = re.search(r"<v>([^<]*)</v>", cell.group(2))
            if raw and raw.group(1).strip():
                value = _number(raw.group(1))
        values[coord] = value
    return values
