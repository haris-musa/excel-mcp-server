"""Excel's 1900 calendar, with its day 0 and its non-existent 29 February 1900, and the 1904 date
system, whose day 0 is 1 January 1904."""

import datetime as dt
import math
from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar

from openpyxl.utils.datetime import MAC_EPOCH

LAST_SERIAL = 2_958_465  # 31 December 9999
# How many days later than the 1900 calendar the calculated workbook starts to count. The date
# functions take only numbers, so the calculator sets it for them.
_shift: ContextVar[int] = ContextVar("shift", default=0)
_HALF_SECOND = 0.5 / 86_400


@contextmanager
def date_system(epoch: dt.datetime) -> Iterator[None]:
    """Read and write serial numbers as a workbook with this epoch does."""
    token = _shift.set(1462 if epoch == MAC_EPOCH else 0)
    try:
        yield
    finally:
        _shift.reset(token)


def calendar_shift() -> int:
    """The days between a serial number of the 1900 calendar and the workbook's own."""
    return _shift.get()


def is_serial(day: int) -> bool:
    """Whether a day has a date: day 0 to 31 December 9999."""
    return 0 <= day <= LAST_SERIAL - calendar_shift()


def serial_day(serial: float) -> int:
    """The day a serial number falls on once Excel has rounded it to the second."""
    return math.floor(serial + _HALF_SECOND)


def serial_clock(serial: float) -> tuple[int, int, int]:
    """(hour, minute, second) of a serial number. Excel works them out one after the other, and
    only the same steps round a half second to the same side."""
    hours = (serial + _HALF_SECOND) % 1 * 24
    hour = int(hours)
    minutes = (hours - hour) * 60
    minute = int(minutes)
    return hour, minute, int((minutes - minute) * 60)


def month_day_year(serial: int) -> tuple[int, int, int]:
    """(year, month, day) of a serial number that has a date, as Excel shows it."""
    serial += calendar_shift()
    if serial == 0:
        return 1900, 1, 0
    if serial == 60:
        return 1900, 2, 29
    start = dt.date(1899, 12, 31) if serial < 60 else dt.date(1899, 12, 30)
    date = start + dt.timedelta(days=serial)
    return date.year, date.month, date.day


def day_of_week(serial: int) -> int:
    """0 for Sunday: serial 1, which Excel calls 1 January 1900, is a Sunday."""
    return (serial + calendar_shift() - 1) % 7
