"""Applying the criteria a file already stores, as Excel's Reapply does."""

import datetime as dt
import re

from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.worksheet import filters as xl
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.wildcard import Wildcard
from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations.comparison import FormulaResults, as_number, cell_value, date_epoch
from excel_mcp.operations.filter_criteria import (
    FilterColumn,
    FilterCondition,
    Operator,
    Test,
    average_filter,
    compare_filter,
    top_filter,
    values_filter,
)
from excel_mcp.refs import CellRange

_NAMES: dict[str, Operator] = {
    "equal": "equals",
    "notEqual": "not_equals",
    "greaterThan": "greater_than",
    "greaterThanOrEqual": "greater_or_equal",
    "lessThan": "less_than",
    "lessThanOrEqual": "less_or_equal",
}


def stored_test(
    sheet: Worksheet, area: CellRange, column: xl.FilterColumn, values: FormulaResults
) -> Test:
    """The test that shows the rows ``column``'s stored criteria show."""
    epoch = date_epoch(sheet)
    numbers = [
        n
        for row in range(area.min_row + 1, area.max_row + 1)
        if (n := as_number(cell_value(sheet.cell(row, area.min_col + column.colId), values), epoch))
        is not None
    ]
    if column.filters is not None:
        return _values(column.filters, epoch)
    if column.customFilters is not None:
        tests = [_custom(item, epoch) for item in column.customFilters.customFilter]
        combine = all if column.customFilters._and else any
        return lambda cell, value: combine(test(cell, value) for test in tests)
    if column.top10 is not None:
        top = column.top10.top is not False
        item = FilterColumn(
            column="",
            type="top" if top else "bottom",
            count=int(column.top10.val or 1),
            percent=bool(column.top10.percent),
        )
        return top_filter(item, numbers, epoch)[1]
    if column.dynamicFilter is not None and column.dynamicFilter.type in (
        "aboveAverage",
        "belowAverage",
    ):
        kind = "above_average" if column.dynamicFilter.type == "aboveAverage" else "below_average"
        return average_filter(kind, numbers, epoch)[1]
    if column.colorFilter is not None:
        return _color(sheet, column.colorFilter)
    raise InvalidArgumentError(
        f"The filter on column {column.colId + area.min_col} uses criteria that cannot be "
        "applied again here. Remove the filter first (set_sheet_layout auto_filter "
        "remove=true) and set it again afterwards."
    )


def _values(stored: xl.Filters, epoch: dt.datetime) -> Test:
    wanted = ([""] if stored.blank else []) + list(stored.filter)
    shows = values_filter(wanted, epoch)[1] if wanted else None
    # A date group names a year, a month of it, a day of that, and so on. openpyxl reads floats.
    groups = {
        tuple(
            int(part)
            for part in (d.year, d.month, d.day, d.hour, d.minute, d.second)
            if part is not None
        )
        for d in stored.dateGroupItem
    }

    def test(cell: Cell | MergedCell, value: object) -> bool:
        if isinstance(value, dt.date):
            moment = value.timetuple()[:6]
            return any(moment[:length] in groups for length in range(1, 7))
        return shows is not None and shows(cell, value)

    return test


def _custom(item: xl.CustomFilter, epoch: dt.datetime) -> Test:
    """Excel's test for a stored criterion: ~ escapes and * ? wildcards count only in criteria
    that have * or ?, and an equality with them matches text cells against the whole pattern."""
    name, text = _NAMES[item.operator or "equal"], str(item.val)
    if "*" in text or "?" in text:
        # Excel ignores a ~ with nothing after it.
        if (len(text) - len(text.rstrip("~"))) % 2:
            text = text[:-1]
        if name in ("equals", "not_equals"):
            pattern, negate = Wildcard(text), name == "not_equals"
            return lambda cell, value: (
                (isinstance(value, str) and pattern.fullmatch(value)) != negate
            )
        text = re.sub("~(.)", r"\1", text)
    try:
        condition = FilterCondition(operator=name, value=float(text))
    except ValueError:
        condition = FilterCondition(operator=name, value=text)
    return compare_filter([condition], "and", epoch)[1]


def _color(sheet: Worksheet, stored: xl.ColorFilter) -> Test:
    styles = sheet.parent._differential_styles  # pyright: ignore[reportOptionalMemberAccess, reportAttributeAccessIssue]
    fill = styles[stored.dxfId].fill
    rgb = fill.fgColor.rgb if fill.fgColor.type == "rgb" else fill.bgColor.rgb
    return lambda cell, value: cell.fill.fill_type == "solid" and cell.fill.fgColor.rgb == rgb
