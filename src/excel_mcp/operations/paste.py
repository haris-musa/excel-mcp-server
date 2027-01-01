"""Copying a range the way Excel's Copy and Paste Special do."""

import datetime as dt
import re
from copy import copy
from dataclasses import dataclass
from typing import Any, Literal

from openpyxl.cell.cell import Cell
from openpyxl.cell.rich_text import CellRichText
from openpyxl.comments import Comment
from openpyxl.utils.cell import column_index_from_string, get_column_letter
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.values import ExcelError
from excel_mcp.errors import InvalidArgumentError
from excel_mcp.formulas import storable_formula
from excel_mcp.operations.cells import store_value, writable_cell
from excel_mcp.operations.comparison import FormulaResults, date_epoch
from excel_mcp.refs import (
    MAX_COLUMN,
    MAX_ROW,
    CellRange,
    cell_name,
    parse_cell,
    parse_range,
    row_number,
)
from excel_mcp.rewrite import ReferenceRewriter
from excel_mcp.shared_translator import SharedTranslator
from excel_mcp.workspace import sheet_names

PasteMode = Literal["all", "values", "formulas", "formats"]

_CELL = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)")
_WHOLE_LINE = re.compile(r"\$?[A-Za-z]{1,3}|\$?\d+")


def copy_range(
    source: Worksheet,
    ref: str,
    target: Worksheet,
    at: str,
    *,
    paste: PasteMode,
    transpose: bool,
    skip_blanks: bool,
    results: FormulaResults,
    max_cells: int,
    notes: bool = True,
) -> str:
    """Copy cells; relative references in formulas shift the way Excel shifts them.

    ``results`` holds the calculated results of the source, for pasting values.
    Paste ``all`` also copies merged ranges and, unless ``notes`` is false (Fill, which
    leaves notes alone), each cell's note, replacing any note at the destination.
    """
    area = parse_range(ref).within(max_cells)
    first_row, first_col = parse_cell(at)
    rows, cols = (area.cols, area.rows) if transpose else (area.rows, area.cols)
    destination = CellRange(first_row, first_col, first_row + rows - 1, first_col + cols - 1)
    epoch = date_epoch(target)
    snapshot = [
        (
            cell.row,
            cell.column,
            cell.value,
            cell.data_type,
            copy(cell._style),
            copy(cell.hyperlink),
            copy(cell.comment) if cell.comment else None,
        )
        for row in source.iter_rows(
            min_row=area.min_row, max_row=area.max_row, min_col=area.min_col, max_col=area.max_col
        )
        for cell in row
    ]
    merges = _copied_merges(source, area, destination, transpose) if paste == "all" else []
    if paste == "all":
        # A destination merge is only replaced when the paste recreates it exactly;
        # any other overlap is refused, as writes to merged cells are elsewhere,
        # rather than silently unmerging part of the sheet the paste does not cover.
        for merged in list(target.merged_cells.ranges):
            existing = CellRange.of(merged)
            if existing in merges:
                target.unmerge_cells(str(merged))
            elif existing.overlaps(destination) and (
                any(copied.overlaps(existing) for copied in merges)
                or _overlap(existing, destination)
                != (existing.min_row, existing.min_col, existing.min_row, existing.min_col)
            ):
                raise InvalidArgumentError(
                    f"{existing} is a merged range at the destination; "
                    "paste to an unmerged range or unmerge it first."
                )
    names = sheet_names(target)
    for row, col, value, data_type, style, link, note in snapshot:
        if skip_blanks and value is None and cell_name(row, col) not in results:
            continue
        down, right = row - area.min_row, col - area.min_col
        if transpose:
            down, right = right, down
        cell = writable_cell(target, first_row + down, first_col + right)
        origin = (row, col)
        if paste != "formats":
            _paste_content(cell, origin, value, data_type, paste, transpose, results, names, epoch)
        if paste in ("all", "formats"):
            cell._style = style
        if paste == "all":
            cell.hyperlink = link
            if notes:
                if (
                    note
                    and (note.author or "").startswith("tc=")
                    and (target is not source or origin != (cell.row, cell.column))
                ):
                    # A thread belongs to one cell. Paste its displayed note as plain text.
                    note = Comment(note.text, "", note.height, note.width)
                cell.comment = note
    for merged in merges:
        target.merge_cells(str(merged))
    return str(destination)


def _overlap(a: CellRange, b: CellRange) -> tuple[int, int, int, int]:
    return (
        max(a.min_row, b.min_row),
        max(a.min_col, b.min_col),
        min(a.max_row, b.max_row),
        min(a.max_col, b.max_col),
    )


def _copied_merges(
    source: Worksheet, area: CellRange, destination: CellRange, transpose: bool
) -> list[CellRange]:
    """The source's merged ranges, clipped to the copied area and moved to the destination."""
    copied = []
    for merged in source.merged_cells.ranges:
        whole = CellRange.of(merged)
        if not whole.overlaps(area):
            continue
        clipped = CellRange(
            max(whole.min_row, area.min_row),
            max(whole.min_col, area.min_col),
            min(whole.max_row, area.max_row),
            min(whole.max_col, area.max_col),
        )
        if clipped.size < 2:
            continue
        down, right = clipped.min_row - area.min_row, clipped.min_col - area.min_col
        height, width = clipped.rows, clipped.cols
        if transpose:
            down, right, height, width = right, down, width, height
        copied.append(
            CellRange(
                destination.min_row + down,
                destination.min_col + right,
                destination.min_row + down + height - 1,
                destination.min_col + right + width - 1,
            )
        )
    return copied


def _paste_content(
    cell: Cell,
    origin: tuple[int, int],
    value: Any,
    data_type: str,
    paste: PasteMode,
    transpose: bool,
    results: FormulaResults,
    names: list[str],
    epoch: dt.datetime,
) -> None:
    if isinstance(value, ArrayFormula):
        raise InvalidArgumentError(
            f"{get_column_letter(origin[1])}{origin[0]} holds an array formula, "
            "which cannot be copied."
        )
    if paste == "values" and (data_type == "f" or cell_name(*origin) in results):
        value = results[cell_name(*origin)]
        if isinstance(value, ExcelError):
            cell.value, cell.data_type = value.code, "e"
            return
        cell.value = (
            _serial(value, epoch) if isinstance(value, dt.date | dt.time | dt.timedelta) else value
        )
        if isinstance(value, str):
            cell.data_type = "s"
    elif data_type == "f":
        formula = _moved_formula(str(value), origin, (cell.row, cell.column), transpose)
        cell.value = storable_formula(formula, names)
    elif paste == "all" or data_type == "e":
        cell.value = value
        cell.data_type = data_type
    elif isinstance(value, dt.date | dt.time | dt.timedelta):
        cell.value = _serial(value, epoch)
    else:
        store_value(cell, str(value) if isinstance(value, CellRichText) else value)


def _serial(value: dt.date | dt.time | dt.timedelta, epoch: dt.datetime) -> float:
    return float(to_excel(value, epoch))


def _moved_formula(
    formula: str, origin: tuple[int, int], destination: tuple[int, int], transpose: bool
) -> str:
    start = f"{get_column_letter(origin[1])}{origin[0]}"
    end = f"{get_column_letter(destination[1])}{destination[0]}"
    if not transpose:
        return SharedTranslator(formula, origin=start).translate_formula(end)
    return _Transposer(origin, destination).formula(formula, "")


@dataclass
class _Transposer(ReferenceRewriter):
    """Rewrites a formula as Excel does when it is copied with its rows and columns swapped."""

    origin: tuple[int, int]
    destination: tuple[int, int]

    def reference(self, text: str, host: str) -> str:
        return _transposed_reference(text, self.origin, self.destination)


def _transposed_reference(
    reference: str, origin: tuple[int, int], destination: tuple[int, int]
) -> str:
    """Excel turns a relative offset of (rows, columns) into (columns, rows) when transposing.

    References with a "$" stay as they are.
    """
    sheet, bang, cells = reference.rpartition("!")
    corners = cells.split(":")
    if len(corners) == 2 and all(_WHOLE_LINE.fullmatch(corner) for corner in corners):
        raise InvalidArgumentError(
            "Formulas with whole row or column references cannot be transposed."
        )
    moved = []
    for corner in corners:
        match = _CELL.fullmatch(corner)
        if match is None:
            return reference
        column_fixed, letters, row_fixed, digits = match.groups()
        if column_fixed or row_fixed:
            moved.append(corner)
            continue
        column, row = column_index_from_string(letters.upper()), row_number(digits)
        if row > MAX_ROW or column > MAX_COLUMN:  # a name
            return reference
        new_row = destination[0] + column - origin[1]
        new_col = destination[1] + row - origin[0]
        if not (1 <= new_row <= MAX_ROW and 1 <= new_col <= MAX_COLUMN):
            raise InvalidArgumentError(f"Transposing {reference!r} would move it off the sheet.")
        moved.append(f"{get_column_letter(new_col)}{new_row}")
    return sheet + bang + ":".join(moved)
