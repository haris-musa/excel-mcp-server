"""Fill Down, Fill Right and Fill Series."""

import calendar
import datetime as dt
import math
from fractions import Fraction
from typing import Literal

from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations.cells import writable_cell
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
    limit = _limit(series, stop, unit)
    for first_row, first_col in _seed_positions(area, down):
        seed = sheet.cell(first_row, first_col)
        for index, value in enumerate(_values(seed.value, series, step, unit, count, limit)):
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
    seed = sheet.cell(area.min_row, area.min_col)
    limit = _limit(series, stop, unit)
    count = len(_values(seed.value, series, step, unit, max_cells + 1, limit))
    if count > max_cells:
        raise InvalidArgumentError(f"The series would fill more than {max_cells:,} cells.")
    last_row = min(area.min_row + count - 1, MAX_ROW) if down else area.min_row
    last_col = area.min_col if down else min(area.min_col + count - 1, MAX_COLUMN)
    return CellRange(area.min_row, area.min_col, last_row, last_col)


def _limit(series: Series, stop: str | float | None, unit: DateUnit) -> float | None:
    if stop is None:
        return None
    if series == "date":
        date = parse_iso_date(stop) if isinstance(stop, str) else None
        if date is None:
            raise InvalidArgumentError("For a date series, stop is a date such as '2026-12-31'.")
        return float(to_excel(date))
    if isinstance(stop, str):
        raise InvalidArgumentError("For a number series, stop is a number.")
    value = float(stop)
    if not math.isfinite(value):
        raise InvalidArgumentError("For a number series, stop is a finite number.")
    return value


def _values(
    seed: object, series: Series, step: float, unit: DateUnit, count: int, limit: float | None
) -> list[int | float | dt.date]:
    """The seed and its successors, up to ``count`` values and not past ``limit``."""
    if series == "date":
        return _date_values(seed, step, unit, count, limit)
    if series == "copy":
        raise InvalidArgumentError("Copy fill does not generate a series.")
    return _number_values(seed, series, step, count, limit)


def _date_values(
    seed: object, step: float, unit: DateUnit, count: int, limit: float | None
) -> list[int | float | dt.date]:
    if not isinstance(seed, dt.date):
        raise InvalidArgumentError("A date series starts from a date cell.")
    if not math.isfinite(step) or step != int(step):
        raise InvalidArgumentError("A date series needs a whole-number step.")
    whole_step = int(step)
    rising = count > 1 and whole_step >= 0
    values: list[int | float | dt.date] = []
    for index in range(count):
        try:
            value = _add_dates(seed, unit, whole_step * index)
        except (OverflowError, ValueError):
            if limit is not None and index > 0:
                break
            raise InvalidArgumentError(
                "The series goes past the last date a cell can hold."
            ) from None
        number = float(to_excel(value))
        if limit is not None and (number > limit if rising else number < limit):
            break
        values.append(value)
    return values


def _number_values(
    seed: object,
    series: Literal["linear", "growth"],
    step: float,
    count: int,
    limit: float | None,
) -> list[int | float | dt.date]:
    if isinstance(seed, bool) or not isinstance(seed, int | float):
        raise InvalidArgumentError("A number series starts from a number cell.")
    if series == "growth" and step == 0:
        raise InvalidArgumentError("A growth series needs a step other than 0.")
    if count <= 0:
        return []
    raw0, n0 = _number_step(seed, series, step, 0, 0.0)
    if not math.isfinite(n0):
        raise InvalidArgumentError("The series grows too large for a cell.")
    if not math.isfinite(step):
        raise InvalidArgumentError("The series grows too large for a cell.")
    if count == 1:
        if limit is not None and n0 < limit:
            return []
        return [_cell_number(n0)]
    raw1, n1 = _number_step(seed, series, step, 1, raw0)
    rising = n1 >= n0
    if limit is not None and (n0 > limit if rising else n0 < limit):
        return []
    values: list[int | float | dt.date] = [_cell_number(n0)]
    prev_raw = raw0
    for index in range(1, count):
        raw, number = (
            (raw1, n1) if index == 1 else _number_step(seed, series, step, index, prev_raw)
        )
        if not math.isfinite(number):
            if limit is not None and (number > limit if rising else number < limit):
                break
            raise InvalidArgumentError("The series grows too large for a cell.")
        if limit is not None and (number > limit if rising else number < limit):
            break
        values.append(_cell_number(number))
        prev_raw = raw
    return values


def _number_step(
    seed: int | float,
    series: Literal["linear", "growth"],
    step: float,
    index: int,
    prev_raw: float,
) -> tuple[float, float]:
    """Compute ``(raw, rounded)`` for ``index``, falling back to stepping from ``prev_raw``."""
    try:
        if series == "linear":
            raw = float(seed + step * index)
        else:
            raw = 0.0 if seed == 0 else float(seed * step**index)
    except OverflowError:
        raw = math.nan
    if not math.isfinite(raw) and index > 0:
        if series == "linear":
            exact = Fraction(seed) + Fraction(step) * index
            try:
                raw = float(exact)
            except OverflowError:
                raw = math.inf if exact > 0 else -math.inf
        else:
            raw = prev_raw * step
    rounded = float(f"{raw:.15g}") if math.isfinite(raw) else raw
    return raw, rounded


def _cell_number(number: float) -> int | float:
    return int(number) if abs(number) < 1e15 and number == int(number) else number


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
