"""Cell values as filters and Remove Duplicates compare them."""

import datetime as dt
from typing import cast

from openpyxl import Workbook
from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.utils.datetime import MAC_EPOCH, to_excel
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.numberformat import shows_date
from excel_mcp.calc.values import ExcelError
from excel_mcp.date_cells import Moment
from excel_mcp.values import CellValue, plain_value

FormulaResults = dict[str, CellValue | dt.datetime | dt.time | dt.timedelta | ExcelError]
"""Results by cell name: of formula cells, and of empty cells that an array formula fills."""


def has_result(cell: Cell | MergedCell) -> bool:
    """Whether the value of a cell is to be looked up in `FormulaResults`."""
    return cell.data_type == "f" or cell.value is None


def cell_value(cell: Cell | MergedCell, results: FormulaResults) -> object:
    """The cell's value; for a formula, its calculated result. Errors come as their text."""
    if isinstance(cell.value, dt.time):
        return with_day(cell.value, cell.number_format, date_epoch(cast(Worksheet, cell.parent)))
    if not has_result(cell):
        return plain_value(cell.value)
    value = results.get(cell.coordinate)
    return value.code if isinstance(value, ExcelError) else value


def is_error(cell: Cell | MergedCell, results: FormulaResults) -> bool:
    """Whether the cell holds an error value, which no text equals."""
    if has_result(cell):
        return isinstance(results.get(cell.coordinate), ExcelError)
    return cell.data_type == "e"


def with_day(moment: Moment, number_format: str, epoch: dt.datetime) -> Moment:
    """What a cell with this number format holds. Number 0 is a day in the 1904 date system,
    where openpyxl reads a time without a date; the format tells whether the cell shows the day."""
    if (
        isinstance(moment, dt.time)
        and epoch == MAC_EPOCH
        and shows_date(float(to_excel(moment)), number_format)
    ):
        return dt.datetime.combine(epoch, moment)
    return moment


def date_epoch(sheet: Worksheet) -> dt.datetime:
    """The day the workbook counts dates from: Excel has a 1900 and a 1904 date system."""
    return cast(Workbook, sheet.parent).epoch


def as_number(value: object, epoch: dt.datetime) -> float | None:
    """The number Excel compares for a number or a date (as a serial number counted from the
    workbook's ``epoch``), else None."""
    if isinstance(value, dt.date | dt.time | dt.timedelta):
        return float(to_excel(value, epoch))
    if isinstance(value, int | float) and not isinstance(value, bool):
        return float(value)
    return None
