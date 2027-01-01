"""Sorting the rows of a range the way Excel's Sort command does."""

import datetime as dt
import unicodedata
from collections.abc import Iterable
from copy import copy
from dataclasses import dataclass, replace
from typing import Any, Literal, cast

from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.comments import Comment
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import Field

from excel_mcp.errors import InvalidArgumentError
from excel_mcp.formulas import storable_formula
from excel_mcp.inputs import InputModel
from excel_mcp.operations.columns import find_column
from excel_mcp.operations.comparison import date_epoch
from excel_mcp.package.arrays import array_ranges
from excel_mcp.refs import CellRange, parse_cell, parse_range
from excel_mcp.rewrite import Mover
from excel_mcp.text_budget import TextBudget
from excel_mcp.workspace import sheet_names

Order = Literal["ascending", "descending"]

# Ascending order of value kinds; blanks always go last.
_NUMBER, _TEXT, _BOOLEAN, _ERROR, _BLANK = range(5)

SortValue = tuple[int, Any]


class SortKey(InputModel):
    column: str = Field(description="Header text (if has_header) or column letter.")
    order: Order = "ascending"


@dataclass
class Saved:
    """A cell as it was before sorting."""

    value: Any  # whatever openpyxl stored: text, number, date, formula
    data_type: str
    style: StyleArray
    note: Comment | None
    link: Hyperlink | None
    origin: str


@dataclass
class _Row:
    cells: list[Saved]
    keys: list[SortValue]


def sort_range(
    sheet: Worksheet, ref: str, keys: list[SortKey], has_header: bool, max_cells: int
) -> int:
    """Sort a range's rows, moving values, styles, notes and links together.

    Rows hidden by a filter or by hand stay where they are, as in Excel: moving them would show
    rows that fail the filter. Hidden rows in an outline group are rejected: Excel moves groups
    whole, which this does not.
    Returns the number of hidden rows left in place.
    """
    area = parse_range(ref).within(max_cells)
    if any(area.overlaps(CellRange.of(m)) for m in sheet.merged_cells.ranges):
        raise InvalidArgumentError(
            f"{area} contains merged cells, which cannot be sorted. Unmerge them first."
        )
    first_row = area.min_row + has_header
    if first_row >= area.max_row:
        raise InvalidArgumentError(f"{area} has fewer than two rows to sort.")
    reject_array_parts(sheet, replace(area, min_row=first_row))
    visible = []
    for row in range(first_row, area.max_row + 1):
        dimension = sheet.row_dimensions.get(row)
        if dimension is None or not dimension.hidden:
            visible.append(row)
            continue
        if dimension.outlineLevel:
            raise InvalidArgumentError(
                f"{area} has hidden rows in an outline group; sorting cannot keep groups together."
            )
        # Writing the visible rows back rejects array formulas there; one anchored in a hidden
        # row can fill visible cells.
        for (cell,) in sheet.iter_cols(area.min_col, area.max_col, row, row):
            if cell.data_type == "f" and not isinstance(cell.value, str):
                raise _array_error(cell.coordinate)
    if len(visible) < 2:
        raise InvalidArgumentError(
            f"{area} has fewer than two visible rows to sort; hidden rows stay in place."
        )
    key_offsets = [find_column(sheet, area, key.column, has_header) - area.min_col for key in keys]

    budget = TextBudget(
        max_cells,
        "Sorting would compare more than {limit} characters of text. Sort fewer rows, or raise "
        "--max-cells.",
    )
    epoch = date_epoch(sheet)
    rows = [
        _snapshot(cells, key_offsets, budget, epoch)
        for row in visible
        for cells in sheet.iter_rows(
            min_row=row, max_row=row, min_col=area.min_col, max_col=area.max_col
        )
    ]
    # Sorting is stable: sorting by the last key first lets earlier keys take precedence.
    for index in reversed(range(len(keys))):
        _sort_by_key(rows, index, descending=keys[index].order == "descending")
    write_rows(sheet, area.min_col, visible, [row.cells for row in rows])
    return area.max_row - first_row + 1 - len(visible)


def _sort_by_key(rows: list[_Row], index: int, *, descending: bool) -> None:
    rows.sort(key=lambda row: row.keys[index], reverse=descending)
    rows.sort(key=lambda row: row.keys[index][0] == _BLANK)


def save_cells(row: tuple[Cell | MergedCell, ...]) -> list[Saved]:
    return [
        Saved(
            cell.value,
            cell.data_type,
            copy(cell._style),
            copy(cell.comment) if cell.comment else None,
            copy(cell.hyperlink) if cell.hyperlink else None,
            cell.coordinate,
        )
        for cell in row
    ]


def _snapshot(
    row: tuple[Cell | MergedCell, ...],
    key_offsets: list[int],
    budget: TextBudget,
    epoch: dt.datetime,
) -> _Row:
    return _Row(
        save_cells(row), [_sort_value(row[offset], budget, epoch) for offset in key_offsets]
    )


def _sort_value(cell: Cell | MergedCell, budget: TextBudget, epoch: dt.datetime) -> SortValue:
    if cell.data_type == "f":
        raise InvalidArgumentError(
            f"{cell.coordinate} is a formula, and its result is unknown until Excel "
            "recalculates. Sort by a column of values."
        )
    value = cell.value
    if value is None:
        return _BLANK, 0
    if cell.data_type == "e":
        return _ERROR, 0
    if isinstance(value, bool):
        return _BOOLEAN, value
    if isinstance(value, dt.datetime | dt.date | dt.time | dt.timedelta):
        return _NUMBER, float(to_excel(value, epoch))
    if isinstance(value, int | float):
        return _NUMBER, value
    text = str(value)
    budget.spend(len(text))
    return _TEXT, _text_key(text)


def _text_key(text: str) -> tuple[object, ...]:
    """Order text like Excel: ignoring case, hyphens and apostrophes, then by accents, then by
    how many hyphens and apostrophes there are. Symbols come before digits and letters."""
    decomposed = unicodedata.normalize("NFD", text.casefold())
    kept = "".join(c for c in decomposed if c not in "-'")
    # One flag character ahead of each character orders symbols first, as a tuple per character
    # would, in a string rather than an object per character.
    base = "".join(("1" if c.isalnum() else "0") + c for c in kept if not unicodedata.combining(c))
    return base, kept, len(decomposed) - len(kept)


def reject_array_parts(sheet: Worksheet, area: CellRange) -> None:
    """Refuse to move rows of cells that an array formula fills, as Excel does."""
    for array in array_ranges(sheet):
        if area.overlaps(array):
            raise _array_error(array.top_left)


class _RowMover(Mover):
    """A reference that names a sheet stays when its row is sorted, even if that is the sheet
    sorted."""

    def reference(self, text: str, host: str) -> str:
        return text if "!" in text else super().reference(text, host)


def _array_error(origin: str) -> InvalidArgumentError:
    return InvalidArgumentError(
        f"{origin} holds an array or data table formula, which cannot be sorted."
    )


def write_rows(
    sheet: Worksheet, first_col: int, positions: Iterable[int], rows: list[list[Saved]]
) -> None:
    """Put saved rows back at the row numbers in ``positions``, their formulas moved as Excel
    moves them."""
    names = sheet_names(sheet)
    for position, row in zip(positions, rows, strict=True):
        for col_offset, saved in enumerate(row):
            # Merged cells are rejected before sorting, so this is always a real cell.
            cell = cast(Cell, sheet.cell(position, first_col + col_offset))
            if saved.data_type == "f":
                if not isinstance(saved.value, str):
                    raise _array_error(saved.origin)
                formula = _RowMover(position - parse_cell(saved.origin)[0], 0).formula(
                    saved.value, sheet.title
                )
                cell.value = storable_formula(formula, names)
            else:
                cell.value = saved.value
                cell.data_type = saved.data_type
            cell._style = copy(saved.style)
            cell.comment = saved.note
            cell.hyperlink = saved.link
