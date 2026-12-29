"""Cell values as filters and Remove Duplicates compare them."""

import datetime as dt

from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.utils.datetime import to_excel

from excel_mcp.calc.values import ExcelError
from excel_mcp.values import CellValue, plain_value

FormulaResults = dict[str, CellValue | dt.datetime | dt.time | dt.timedelta | ExcelError]


def cell_value(cell: Cell | MergedCell, results: FormulaResults) -> object:
    """The cell's value; for a formula, its calculated result. Errors come as their text."""
    if cell.data_type != "f":
        return plain_value(cell.value)
    value = results.get(cell.coordinate)
    return value.code if isinstance(value, ExcelError) else value


def is_error(cell: Cell | MergedCell, results: FormulaResults) -> bool:
    """Whether the cell holds an error value, which no text equals."""
    if cell.data_type == "f":
        return isinstance(results.get(cell.coordinate), ExcelError)
    return cell.data_type == "e"


def as_number(value: object, epoch: dt.datetime | None = None) -> float | None:
    """The number Excel compares for a number or date (as a serial number), else None."""
    if isinstance(value, dt.date | dt.time | dt.timedelta):
        return float(to_excel(value) if epoch is None else to_excel(value, epoch))
    if isinstance(value, int | float) and not isinstance(value, bool):
        return float(value)
    return None
