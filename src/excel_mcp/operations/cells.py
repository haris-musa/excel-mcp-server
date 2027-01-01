"""Reading, writing, clearing, copying and searching cell contents."""

import datetime as dt
from collections.abc import Callable, Iterator
from contextlib import closing
from typing import cast

from openpyxl import Workbook
from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.utils.datetime import MAC_EPOCH, to_excel
from openpyxl.worksheet._read_only import ReadOnlyWorksheet
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel

from excel_mcp.calc.numberformat import shows_date
from excel_mcp.config import Limits
from excel_mcp.date_cells import Moment
from excel_mcp.errors import InvalidArgumentError, LimitExceededError
from excel_mcp.lazy_source import read_zip_member
from excel_mcp.lazy_workbook import LazyCells, held_cells
from excel_mcp.operations.date_width import FITTED_WIDTHS, widen_for_dates
from excel_mcp.operations.hyperlinks import Link, set_link
from excel_mcp.operations.spill import spill_formulas
from excel_mcp.operations.used_range import used_range_in
from excel_mcp.refs import (
    MAX_COLUMN,
    MAX_ROW,
    CellRange,
    cell_name,
    parse_cell,
    parse_clamped_range,
    parse_range,
)
from excel_mcp.text_budget import CHARS_PER_CELL, TextBudget
from excel_mcp.values import CellValue, date_number_format, to_cell, to_json, typed_value
from excel_mcp.workspace import sheet_names
from excel_mcp.xlfn import display_formula
from excel_mcp.xlsb.worksheet import BinaryCell, BinaryWorksheet


class RangeData(BaseModel):
    range: str
    values: list[list[CellValue]]
    next_range: str | None = None
    uncalculated: dict[str, str] | None = None


class WriteResult(BaseModel):
    sheet: str
    range: str
    cells_written: int
    blocked: list[str] | None = None


class FindResult(BaseModel):
    matches: dict[str, dict[str, CellValue]]
    truncated: bool = False


def stored_cells(sheet: Worksheet) -> Iterator[Cell]:
    """Cells that hold a value, row by row.

    Iterating the stored cells directly avoids creating empty cells for every
    position up to max_row x max_column, as iter_rows() would.
    """
    for _, cell in sorted(sheet._cells.items()):
        if cell.value is not None:
            yield cell


def described_used_range(sheet: Worksheet) -> CellRange:
    """`used_range` of a sheet that is not being changed: a large sheet's is read from its XML."""
    cells = sheet._cells
    if isinstance(cells, LazyCells) and (found := used_range_in(cells.source.data)):
        return found
    return used_range(sheet)


def stored_cells_in(sheet: Worksheet, area: CellRange) -> Iterator[Cell]:
    """The cells that hold a value inside ``area``; a large sheet parses only those rows."""
    cells = sheet._cells
    if not isinstance(cells, LazyCells):
        yield from (cell for cell in stored_cells(sheet) if area.contains(cell.row, cell.column))
        return
    for row in range(area.min_row, area.max_row + 1):
        for (_, column), cell in cells.in_row(row):
            if area.min_col <= column <= area.max_col and cell.value is not None:
                yield cell


def parsed_cells(sheet: Worksheet) -> Iterator[Cell]:
    """`stored_cells`, but for the rows a large sheet has not parsed, which are as in the file."""
    for _, cell in sorted(held_cells(sheet).items()):
        if cell.value is not None:
            yield cell


def used_range(sheet: Worksheet) -> CellRange:
    """The smallest range containing every cell that has a value.

    Worksheet.max_row/max_column also count cells that only carry formatting.
    """
    cells = list(stored_cells(sheet))
    if not cells:
        return CellRange(1, 1, 1, 1)
    rows = [cell.row for cell in cells]
    cols = [cell.column for cell in cells]
    return CellRange(min(rows), min(cols), max(rows), max(cols))


def streamed_cells(sheet: ReadOnlyWorksheet) -> Iterator[tuple[int, int, object]]:
    """Cells that hold a value as (row, column, value), row by row, in constant memory."""
    if isinstance(sheet, BinaryWorksheet):
        yield from sheet.stored_values()
        return
    # A wrong <dimension> in the file would otherwise cut the pass short.
    sheet.reset_dimensions()
    for row_number, row in enumerate(sheet.iter_rows(max_row=MAX_ROW, values_only=True), start=1):
        for col_number, value in enumerate(row, start=1):
            if value is not None:
                yield row_number, col_number, value


def streamed_used_range(sheet: ReadOnlyWorksheet) -> CellRange:
    """Like used_range, for a streamed sheet: read from the sheet's XML text, or else one full
    pass over its cells."""
    if not sheet.parent.data_only:  # pyright: ignore[reportOptionalMemberAccess]
        found = used_range_in(
            read_zip_member(sheet.parent._archive, sheet._worksheet_path)  # pyright: ignore[reportAttributeAccessIssue, reportOptionalMemberAccess]
        )
        if found is not None:
            return found
    min_row = min_col = MAX_ROW + 1
    max_row = max_col = 0
    for row, col, value in streamed_cells(sheet):
        min_row, max_row = min(min_row, row), max(max_row, row)
        min_col, max_col = min(min_col, col), max(max_col, col)
        if isinstance(value, ArrayFormula):
            array = parse_range(value.ref)
            max_row, max_col = max(max_row, array.max_row), max(max_col, array.max_col)
    if max_row == 0:
        return CellRange(1, 1, 1, 1)
    return CellRange(min_row, min_col, max_row, max_col)


def writable_cell(sheet: Worksheet, row: int, col: int) -> Cell:
    if row > MAX_ROW or col > MAX_COLUMN:
        raise InvalidArgumentError(f"{cell_name(row, col)} is outside the worksheet limits.")
    cell = sheet.cell(row, col)
    if isinstance(cell, MergedCell):
        raise InvalidArgumentError(
            f"{cell.coordinate} is inside a merged range; write to its top-left cell."
        )
    return cell


def store_value(cell: Cell, value: CellValue) -> None:
    """Store a computed value, keeping text as text even if it starts with '='."""
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def read_window(ref: str | None, used_range: Callable[[], CellRange]) -> CellRange:
    """The range to read: ``ref`` (whole columns and rows allowed), else the used range."""
    if ref is None:
        return used_range()
    return parse_clamped_range(ref, used_range)


def dated(moment: Moment | float, number_format: str, epoch: dt.datetime) -> CellValue:
    """What a serial number stands for, as JSON. Number 0 is a day in the 1904 date system, where
    openpyxl reads a time without a date; the cell's format tells whether it shows the day."""
    if (
        isinstance(moment, dt.time)
        and epoch == MAC_EPOCH
        and shows_date(float(to_excel(moment)), number_format)
    ):
        return to_json(dt.datetime.combine(epoch, moment))
    return to_json(moment)


def _shown(cell: Cell | MergedCell | BinaryCell, epoch: dt.datetime) -> CellValue:
    """A cell as JSON: dates as the cell shows them, formulas as they are typed."""
    if isinstance(cell.value, dt.time) and epoch == MAC_EPOCH:
        return dated(cell.value, cell.number_format or "General", epoch)
    value = to_json(cell.value)
    if cell.data_type == "f" and isinstance(value, str) and value.startswith("="):
        return display_formula(value)
    return value


def _shown_cells(sheet: ReadOnlyWorksheet) -> Iterator[tuple[int, int, CellValue]]:
    """`streamed_cells` with the values as JSON."""
    workbook = cast(Workbook, sheet.parent)
    if workbook.data_only and workbook.epoch != MAC_EPOCH:  # the values alone tell everything
        for row_number, col_number, value in streamed_cells(sheet):
            yield row_number, col_number, to_json(value)
        return
    sheet.reset_dimensions()
    for row_number, row in enumerate(sheet.iter_rows(max_row=MAX_ROW), start=1):
        for col_number, cell in enumerate(row, start=1):
            if cell.value is not None:
                yield row_number, col_number, _shown(cell, workbook.epoch)


def searchable(value: CellValue) -> str:
    """The text a search looks at: booleans and whole numbers as Excel shows them."""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def store_typed(cell: Cell, text: str, names: list[str]) -> None:
    """Store ``text`` as if it were typed into the cell: a number, date, formula or text.

    Cells formatted as Text keep it as text; a General cell takes the number format the
    typed value implies (a percent sign gives a percentage).
    """
    if cell.number_format == "@":
        store_value(cell, text)
        return
    value, number_format = typed_value(text, names)
    if text.startswith("="):
        cell.value = value  # pyright: ignore[reportArgumentType]
    else:
        store_value(cell, value)  # pyright: ignore[reportArgumentType]
    if number_format and cell.number_format == "General":
        cell.number_format = number_format


def read_range(
    sheet: ReadOnlyWorksheet,
    ref: str | None,
    max_cells: int,
    errors: set[str] | None = None,
    dates: set[str] | None = None,
) -> RangeData:
    """Read one page of values. ``errors`` and ``dates``, if given, collect the cells that hold
    an error, or a date, time or duration, which the JSON values do not tell from text."""
    target = read_window(ref, lambda: streamed_used_range(sheet))
    if target.cols > max_cells:
        raise LimitExceededError(
            f"Range {target} has {target.cols} columns; at most {max_cells} cells can be "
            "read per call. Read fewer columns."
        )
    last_row = min(target.max_row, target.min_row + max_cells // target.cols - 1)
    rows = sheet.iter_rows(
        min_row=target.min_row,
        max_row=last_row,
        min_col=target.min_col,
        max_col=target.max_col,
    )
    epoch = cast(Workbook, sheet.parent).epoch
    values = []
    characters, limit, cut = 0, max_cells * CHARS_PER_CELL, False
    with closing(rows):
        for row_number, row in enumerate(rows, start=target.min_row):
            line = [_shown(cell, epoch) for cell in row]
            size = sum(len(value) for value in line if isinstance(value, str))
            if characters + size > limit:
                if not values:
                    raise LimitExceededError(
                        f"Row {target.min_row} of {target} holds more than {limit:,} characters of "
                        "text, the limit per page. Read fewer columns."
                    )
                cut = True
                break
            characters += size
            values.append(line)
            for col_number, cell in enumerate(row, start=target.min_col):
                if cell.value is None:
                    continue
                if errors is not None and cell.data_type == "e":
                    errors.add(cell_name(row_number, col_number))
                elif dates is not None and cell.data_type == "d":
                    dates.add(cell_name(row_number, col_number))
    if cut:
        last_row = target.min_row + len(values) - 1
    for row in values:
        while row and row[-1] is None:
            row.pop()
    while values and not values[-1]:
        values.pop()
    read = CellRange(target.min_row, target.min_col, last_row, target.max_col)
    remaining = CellRange(last_row + 1, target.min_col, target.max_row, target.max_col)
    return RangeData(
        range=str(read),
        values=values,
        next_range=str(remaining) if last_row < target.max_row else None,
    )


def write_range(
    sheet: Worksheet,
    at: str,
    rows: list[list[CellValue]],
    links: list[Link],
    max_cells: int,
) -> WriteResult:
    start_row, start_col = parse_cell(at)
    if not any(rows):
        raise InvalidArgumentError("rows must contain at least one value.")
    count = sum(len(row) for row in rows)
    if count > max_cells:
        raise LimitExceededError(f"{count:,} cells exceeds the limit of {max_cells:,} per call.")
    width = max(len(row) for row in rows)
    written = CellRange(start_row, start_col, start_row + len(rows) - 1, start_col + width - 1)
    if written.max_row > MAX_ROW or written.max_col > MAX_COLUMN:
        raise InvalidArgumentError(f"Writing {written} would go past the worksheet limits.")

    for link in links:
        row, col = parse_cell(link.cell)
        if not written.contains(row, col):
            raise InvalidArgumentError(f"Link cell {link.cell} is outside the written {written}.")
    names = sheet_names(sheet)
    converted = [[to_cell(value, names) for value in row] for row in rows]
    formulas = []
    needed: dict[int, float] = {}
    for row_offset, row in enumerate(converted):
        for col_offset, value in enumerate(row):
            cell = writable_cell(sheet, start_row + row_offset, start_col + col_offset)
            cell.value = value
            if number_format := date_number_format(value):
                cell.number_format = number_format
                needed[cell.column] = max(needed.get(cell.column, 0), FITTED_WIDTHS[number_format])
            if cell.data_type == "f":
                formulas.append(cell)
    widen_for_dates(sheet, needed)
    for link in links:
        set_link(writable_cell(sheet, *parse_cell(link.cell)), link)
    blocked = spill_formulas(sheet, formulas, max_cells)
    return WriteResult(
        sheet=sheet.title, range=str(written), cells_written=count, blocked=blocked or None
    )


def clear_range(sheet: Worksheet, ref: str, contents: bool, formats: bool, max_cells: int) -> str:
    target = parse_range(ref).within(max_cells)
    for row in sheet.iter_rows(
        min_row=target.min_row,
        max_row=target.max_row,
        min_col=target.min_col,
        max_col=target.max_col,
    ):
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if contents:
                cell.value = None
            if formats:
                cell.style = "Normal"
            if contents and formats:
                cell.hyperlink = None
    return str(target)


def find_cells(
    sheets: list[ReadOnlyWorksheet],
    query: str,
    exact: bool,
    case_sensitive: bool,
    max_results: int,
    limits: Limits,
) -> FindResult:
    """Cells whose text contains (or equals) ``query``. The text searched and the text returned
    are counted, so a workbook of many cells sharing one long text cannot make a search long or
    its result large."""

    def normalize(text: str) -> str:
        return text if case_sensitive else text.casefold()

    scanned = TextBudget(
        limits.max_loaded_cells,
        "Searching would read more than {limit} characters of text. Search one sheet at a "
        "time, or raise --max-loaded-cells.",
    )
    page = limits.max_read_cells * CHARS_PER_CELL
    needle = normalize(query)
    matches: dict[str, dict[str, CellValue]] = {}
    count = returned = 0
    for sheet in sheets:
        for row, col, shown in _shown_cells(sheet):
            text = searchable(shown)
            scanned.spend(len(text))
            text = normalize(text)
            if not (text == needle if exact else needle in text):
                continue
            if count == max_results or (count and returned + len(text) > page):
                return FindResult(matches=matches, truncated=True)
            matches.setdefault(sheet.title, {})[cell_name(row, col)] = shown
            count += 1
            returned += len(text)
    return FindResult(matches=matches)
