"""Excel's 1900 calendar, with its day 0 and its non-existent 29 February 1900."""

import datetime as dt
import math

LAST_SERIAL = 2_958_465  # 31 December 9999
_HALF_SECOND = 0.5 / 86_400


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
    """(year, month, day) of a serial number from 0 to LAST_SERIAL, as Excel shows it."""
    if serial == 0:
        return 1900, 1, 0
    if serial == 60:
        return 1900, 2, 29
    start = dt.date(1899, 12, 31) if serial < 60 else dt.date(1899, 12, 30)
    date = start + dt.timedelta(days=serial)
    return date.year, date.month, date.day


def day_of_week(serial: int) -> int:
    """0 for Sunday: serial 1, which Excel calls 1 January 1900, is a Sunday."""
    return (serial - 1) % 7
