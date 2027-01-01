"""Remove Duplicates: keep the first of each set of rows that agree on the chosen columns."""

import datetime as dt
from dataclasses import replace

from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.dateparts import date_system
from excel_mcp.calc.textformat import format_number
from excel_mcp.calc.values import FormulaError, UncalculableError
from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations.columns import find_column
from excel_mcp.operations.comparison import (
    FormulaResults,
    as_number,
    cell_value,
    date_epoch,
    is_error,
)
from excel_mcp.operations.sorting import reject_array_parts, save_cells, write_rows
from excel_mcp.refs import CellRange
from excel_mcp.text_budget import TextBudget


def remove_duplicates(
    sheet: Worksheet,
    area: CellRange,
    columns: list[str] | None,
    has_header: bool,
    results: FormulaResults,
    max_cells: int,
) -> int:
    """Move the rows to keep up, empty the rows left at the bottom, and return how many went.

    Rows are equal when the chosen columns hold equal values: text ignores case, text and
    numbers differ, and equal numbers also have to look the same, as in Excel. Other columns
    do not matter. Like Excel, only the range's cells move.
    """
    if any(area.overlaps(CellRange.of(m)) for m in sheet.merged_cells.ranges):
        raise InvalidArgumentError(
            f"{area} contains merged cells, which cannot be processed. Unmerge them first."
        )
    first_row = area.min_row + has_header
    reject_array_parts(sheet, replace(area, min_row=first_row))
    chosen = (
        [find_column(sheet, area, name, has_header) for name in columns]
        if columns
        else list(range(area.min_col, area.max_col + 1))
    )
    budget = TextBudget(
        max_cells,
        "Comparing rows would read more than {limit} characters of text. Use fewer rows, or "
        "raise --max-cells.",
    )
    epoch = date_epoch(sheet)
    seen: set[tuple[object, ...]] = set()
    kept = []
    with date_system(epoch):
        for cells in sheet.iter_rows(
            min_row=first_row, max_row=area.max_row, min_col=area.min_col, max_col=area.max_col
        ):
            key = tuple(
                _comparable(cells[col - area.min_col], results, budget, epoch) for col in chosen
            )
            if key not in seen:
                seen.add(key)
                kept.append(save_cells(cells))
    removed = area.max_row - first_row + 1 - len(kept)
    write_rows(sheet, area.min_col, range(first_row, first_row + len(kept)), kept)
    for cells in sheet.iter_rows(
        min_row=first_row + len(kept),
        max_row=area.max_row,
        min_col=area.min_col,
        max_col=area.max_col,
    ):
        for cell in cells:
            cell.value = None
            cell.style = "Normal"
            cell.comment = None
            cell.hyperlink = None
    return removed


def _comparable(
    cell: Cell | MergedCell, results: FormulaResults, budget: TextBudget, epoch: dt.datetime
) -> tuple[str, object]:
    value = cell_value(cell, results)
    if is_error(cell, results):
        return "error", value
    if isinstance(value, bool):
        return "text", str(value).casefold()
    if (number := as_number(value, epoch)) is not None:
        return "number", (number, _shown(number, cell.number_format))
    if isinstance(value, str):
        budget.spend(len(value))
        return "text", value.casefold()
    return "blank", None


def _shown(number: float, number_format: str) -> tuple[str, str]:
    try:
        return "text", format_number(number, number_format).casefold()
    except FormulaError:  # a negative date, for example, which Excel compares like an empty text
        return "text", ""
    except UncalculableError:  # a format this cannot render is only sure to look like itself
        return "format", number_format
