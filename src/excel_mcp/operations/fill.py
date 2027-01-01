"""Fill Down, Fill Right and Fill Series."""

import calendar
import datetime as dt
import math
from typing import Literal

from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations.cells import writable_cell
from excel_mcp.operations.comparison import date_epoch, with_day
from excel_mcp.operations.paste import copy_range
from excel_mcp.refs import MAX_COLUMN, MAX_ROW, CellRange, cell_name
from excel_mcp.values import parse_iso_date

Direction = Literal["down", "right"]
Series = Literal["copy", "linear", "growth", "date"]
DateUnit = Literal["day", "weekday", "month", "year"]


def fill_range(
    sheet: Worksheet,
    area: CellRange,
    direction: Direction,
    series: Series,
    step: float,
    stop: str | float | None,
    unit: DateUnit,
    max_cells: int,
) -> CellRange:
    """Fill from the first row (down) or first column (right) of ``area`` across the rest.

    ``copy`` repeats the first line as Fill Down and Fill Right do, shifting relative
    references. Series continue each seed cell by ``step``. A single seed cell with a
    ``stop`` fills as far as the stop value allows. Returns the range filled.
    """
    down = direction == "down"
    if series == "copy":
        return _copy_fill(sheet, area, down, max_cells)
    if area.size == 1:
        if stop is None:
            raise InvalidArgumentError("A series from one cell needs a range of cells or a stop.")
        area = _extend(sheet, area, down, series, step, stop, unit, max_cells)
    count = area.rows if down else area.cols
    if count < 2:
        raise InvalidArgumentError(f"Select at least two {'rows' if down else 'columns'} to fill.")
    epoch = date_epoch(sheet)
    limit = _limit(series, stop, epoch)
    for first_row, first_col in _seed_positions(area, down):
        seed = sheet.cell(first_row, first_col)
        for index, value in enumerate(
            _values(_seed_value(seed, epoch), series, step, unit, count, limit, epoch)
        ):
            if index:
                row, col = (
                    (first_row + index, first_col) if down else (first_row, first_col + index)
                )
                cell = writable_cell(sheet, row, col)
                cell.value = value
                cell._style = seed._style
    return area


def _copy_fill(sheet: Worksheet, area: CellRange, down: bool, max_cells: int) -> CellRange:
    count = area.rows if down else area.cols
    if count < 2:
        raise InvalidArgumentError(f"Select at least two {'rows' if down else 'columns'} to fill.")
    area.within(max_cells)
    first = (
        CellRange(area.min_row, area.min_col, area.min_row, area.max_col)
        if down
        else CellRange(area.min_row, area.min_col, area.max_row, area.min_col)
    )
    for index in range(1, count):
        target = (
            (area.min_row + index, area.min_col) if down else (area.min_row, area.min_col + index)
        )
        copy_range(
            sheet,
            str(first),
            sheet,
            cell_name(*target),
            paste="all",
            transpose=False,
            skip_blanks=False,
            results={},
            max_cells=max_cells,
            notes=False,
        )
    return area


def _seed_positions(area: CellRange, down: bool) -> list[tuple[int, int]]:
    if down:
        return [(area.min_row, col) for col in range(area.min_col, area.max_col + 1)]
    return [(row, area.min_col) for row in range(area.min_row, area.max_row + 1)]


def _extend(
    sheet: Worksheet,
    area: CellRange,
    down: bool,
    series: Series,
    step: float,
    stop: str | float,
    unit: DateUnit,
    max_cells: int,
) -> CellRange:
    epoch = date_epoch(sheet)
    seed = sheet.cell(area.min_row, area.min_col)
    limit = _limit(series, stop, epoch)
    room = 1 + (MAX_ROW - area.min_row if down else MAX_COLUMN - area.min_col)
    values = _values(
        _seed_value(seed, epoch), series, step, unit, min(room, max_cells + 1), limit, epoch
    )
    count = len(values)
    if count < 2 or not _approaches(values[0], series, step, stop):
        raise InvalidArgumentError(
            "Nothing to fill: the first cell is at the edge of the sheet, or its series does "
            "not move towards the stop."
        )
    if count > max_cells:
        raise InvalidArgumentError(f"The series would fill more than {max_cells:,} cells.")
    last_row = area.min_row + count - 1 if down else area.min_row
    last_col = area.min_col if down else area.min_col + count - 1
    return CellRange(area.min_row, area.min_col, last_row, last_col)


def _approaches(
    first: int | float | dt.date, series: Series, step: float, stop: str | float
) -> bool:
    """Whether a series that is not past ``stop`` gets there. Excel fills nothing if it does not."""
    if series != "growth" or isinstance(first, dt.date):
        return step != 0
    # Multiplying by a positive step never changes the sign.
    same_sign = min(first, float(stop)) > 0 or max(first, float(stop)) < 0
    return step > 0 and step != 1 and same_sign


def _earliest(epoch: dt.datetime) -> dt.date:
    return max(dt.date(1900, 1, 1), epoch.date())


def _day(value: dt.date) -> dt.date:
    return value.date() if isinstance(value, dt.datetime) else value


def _seed_value(cell: Cell | MergedCell, epoch: dt.datetime) -> object:
    if isinstance(cell.value, dt.time):
        return with_day(cell.value, cell.number_format, epoch)
    return cell.value


def _limit(series: Series, stop: str | float | None, epoch: dt.datetime) -> float | None:
    if stop is None:
        return None
    if series == "date":
        date = parse_iso_date(stop) if isinstance(stop, str) else None
        if date is None:
            raise InvalidArgumentError("For a date series, stop is a date such as '2026-12-31'.")
        earliest = _earliest(epoch)
        if date < earliest:
            raise InvalidArgumentError(
                f"For a date series, stop cannot be earlier than {earliest.isoformat()}."
            )
        return float(to_excel(date, epoch))
    if isinstance(stop, str):
        raise InvalidArgumentError("For a number series, stop is a number.")
    value = float(stop)
    if not math.isfinite(value):
        raise InvalidArgumentError("For a number series, stop is a finite number.")
    return value


def _values(
    seed: object,
    series: Series,
    step: float,
    unit: DateUnit,
    count: int,
    limit: float | None,
    epoch: dt.datetime,
) -> list[int | float | dt.date]:
    """The seed and its successors, up to ``count`` values and not past ``limit``."""
    values: list[int | float | dt.date] = []
    first = 0.0
    rising = True
    for index in range(count):
        try:
            value = _term(seed, series, step, unit, index, epoch)
        except InvalidArgumentError:
            # The seed was fine, so this term is outside the range of a cell and past any limit.
            if index == 0 or limit is None:
                raise
            break
        number = float(to_excel(value, epoch)) if isinstance(value, dt.date) else value
        if index == 0:
            first = number
        elif index == 1:
            rising = number >= first
            # The direction is known only now, so the seed is checked against the limit here.
            if limit is not None and (first > limit if rising else first < limit):
                return []
        if index and limit is not None and (number > limit if rising else number < limit):
            break
        values.append(value)
    return values


def _term(
    seed: object,
    series: Series,
    step: float,
    unit: DateUnit,
    index: int,
    epoch: dt.datetime,
) -> int | float | dt.date:
    if series == "date":
        if not isinstance(seed, dt.date):
            raise InvalidArgumentError("A date series starts from a date cell.")
        if step != int(step):
            raise InvalidArgumentError("A date series needs a whole-number step.")
        try:
            result = _add_dates(seed, unit, int(step) * index)
        except (OverflowError, ValueError):
            if step < 0:
                raise InvalidArgumentError(
                    "The series goes before the earliest date a cell can hold."
                ) from None
            raise InvalidArgumentError(
                "The series goes past the last date a cell can hold."
            ) from None
        if _day(result) < _earliest(epoch):
            raise InvalidArgumentError("The series goes before the earliest date a cell can hold.")
        return result
    if isinstance(seed, bool) or not isinstance(seed, int | float):
        raise InvalidArgumentError("A number series starts from a number cell.")
    if series == "growth" and step == 0:
        raise InvalidArgumentError("A growth series needs a step other than 0.")
    try:
        number = float(f"{seed + step * index if series == 'linear' else seed * step**index:.15g}")
    except OverflowError:
        number = math.inf
    if not math.isfinite(number):
        raise InvalidArgumentError("The series grows too large for a cell.")
    return int(number) if number == int(number) and abs(number) < 1e15 else number


def _add_dates(seed: dt.date, unit: DateUnit, amount: int) -> dt.date:
    if unit == "day":
        return seed + dt.timedelta(days=amount)
    if unit == "weekday":
        return _add_weekdays(seed, amount)
    months = amount * 12 if unit == "year" else amount
    year, month = divmod(seed.year * 12 + seed.month - 1 + months, 12)
    day = min(seed.day, calendar.monthrange(year, month + 1)[1])
    return seed.replace(year=year, month=month + 1, day=day)


def _add_weekdays(seed: dt.date, amount: int) -> dt.date:
    """``amount`` weekdays on from ``seed``: whole weeks at once, then the few days left."""
    if amount == 0:
        return seed
    direction = 1 if amount > 0 else -1
    result = seed
    while result.weekday() >= 5:  # a weekend seed counts from the weekday it follows
        result -= dt.timedelta(days=direction)
    weeks, days = divmod(abs(amount), 5)
    result += dt.timedelta(days=7 * weeks * direction)
    for _ in range(days):
        result += dt.timedelta(days=direction)
        while result.weekday() >= 5:
            result += dt.timedelta(days=direction)
    return result
