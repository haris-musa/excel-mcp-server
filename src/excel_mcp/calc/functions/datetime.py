"""Date and time functions. Serial numbers are Excel's 1900 date system."""

import calendar
import datetime as dt
import math

from excel_mcp.calc.costs import per_count, per_day
from excel_mcp.calc.dateparts import (
    calendar_shift,
    day_of_week,
    is_serial,
    month_day_year,
    serial_clock,
    serial_day,
)
from excel_mcp.calc.functions.helpers import flat
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import (
    NUM,
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    Scalar,
    UncalculableError,
    Value,
    date_to_serial,
    parse_moment,
    scalar,
    serial_to_date,
    to_int,
    to_number,
    to_text,
)

_MAX_STEPS = 1_000_000


def _date(value: Scalar) -> dt.date:
    return serial_to_date(to_number(value))


def _serial(date: dt.date) -> float:
    if date.year > 9999:
        raise FormulaError(NUM)
    return float(date_to_serial(date))


def add_months(date: dt.date, months: int) -> dt.date:
    year, month = divmod(date.year * 12 + date.month - 1 + months, 12)
    if not 1900 <= year <= 9999:
        raise FormulaError(NUM)
    day = min(date.day, calendar.monthrange(year, month + 1)[1])
    return dt.date(year, month + 1, day)


@function("DATE", kind="scalar")
def date_(year: Scalar, month: Scalar, day: Scalar) -> float:
    # Excel rounds each argument down, and takes a day beyond a 16-bit integer as 32767.
    y, m, d = (math.floor(to_number(value)) for value in (year, month, day))
    if not -32768 <= d <= 32767:
        d = 32767
    if 0 <= y <= 1899:
        y += 1900
    if not 1900 <= y <= 9999:
        raise FormulaError(NUM)
    y, m0 = divmod(y * 12 + m - 1, 12)
    if not 1900 <= y <= 9999:  # no day is counted from a month before January 1900
        raise FormulaError(NUM)
    serial = _month_start(dt.date(y, m0 + 1, 1)) + d - 1
    if not is_serial(serial):
        raise FormulaError(NUM)
    return float(serial)


def _month_start(first: dt.date) -> int:
    """Serial of a month's first day. Excel's calendar has a 29 February 1900, so a day is
    added by counting serials, and a month before March 1900 starts one serial lower."""
    if first < dt.date(1900, 3, 1):
        return (first - dt.date(1899, 12, 31)).days - calendar_shift()
    return date_to_serial(first)


def _ymd(serial: Scalar) -> tuple[int, int, int]:
    days = serial_day(to_number(serial))
    if not is_serial(days):
        raise FormulaError(NUM)
    return month_day_year(days)


@function("YEAR", kind="scalar")
def year(serial: Scalar) -> float:
    return float(_ymd(serial)[0])


@function("MONTH", kind="scalar")
def month(serial: Scalar) -> float:
    return float(_ymd(serial)[1])


@function("DAY", kind="scalar")
def day(serial: Scalar) -> float:
    return float(_ymd(serial)[2])


def _clock(serial: Scalar) -> tuple[int, int, int]:
    number = to_number(serial)
    if number < 0 or not is_serial(serial_day(number)):
        raise FormulaError(NUM)
    return serial_clock(number)


@function("HOUR", kind="scalar")
def hour(serial: Scalar) -> float:
    return float(_clock(serial)[0])


@function("MINUTE", kind="scalar")
def minute(serial: Scalar) -> float:
    return float(_clock(serial)[1])


@function("SECOND", kind="scalar")
def second(serial: Scalar) -> float:
    return float(_clock(serial)[2])


@function("TIME", kind="scalar")
def time_(hours: Scalar, minutes: Scalar, seconds: Scalar) -> float:
    h, m, s = to_int(hours), to_int(minutes), to_int(seconds)
    total = h * 3600 + m * 60 + s
    if h > 32767 or m > 32767 or s > 32767 or total < 0:
        raise FormulaError(NUM)
    return (total % 86400) / 86400


@function("TODAY")
def today() -> float:
    return _serial(dt.date.today())


@function("NOW")
def now() -> float:
    moment = dt.datetime.now()
    return (
        _serial(moment.date())
        + (moment - dt.datetime.combine(moment.date(), dt.time())).total_seconds() / 86400
    )


@function("EDATE", kind="scalar")
def edate(start: Scalar, months: Scalar) -> float:
    return _serial(add_months(_date(start), to_int(months)))


@function("EOMONTH", kind="scalar")
def eomonth(start: Scalar, months: Scalar) -> float:
    shifted = add_months(_date(start), to_int(months))
    return _serial(shifted.replace(day=calendar.monthrange(shifted.year, shifted.month)[1]))


@function("DATEVALUE", kind="scalar")
def datevalue(text: Scalar) -> float:
    return float(int(_moment(text)))


@function("TIMEVALUE", kind="scalar")
def timevalue(text: Scalar) -> float:
    return _moment(text) % 1


def _moment(text: Scalar) -> float:
    """The serial of a date or time in text. Excel refuses a number, so also a real date."""
    moment = parse_moment(text) if isinstance(text, str) else None
    if moment is None:
        raise FormulaError(VALUE)
    return moment


@function("DAYS", kind="scalar")
def days(end: Scalar, start: Scalar) -> float:
    first, last = int(to_number(start)), int(to_number(end))
    if not is_serial(first) or not is_serial(last):
        raise FormulaError(NUM)
    return float(last - first)


def days360(start: dt.date, end: dt.date, european: bool) -> int:
    """30/360 as DAYS360 counts it: the end of February becomes the 30th in the start date only."""
    first, last = start.day, end.day
    if not european:
        if _last_of_february(start):
            first = 30
        if last == 31 and first >= 30:
            last = 30
    elif last == 31:
        last = 30
    if first == 31:
        first = 30
    return (end.year - start.year) * 360 + (end.month - start.month) * 30 + last - first


def bond_days360(start: dt.date, end: dt.date) -> int:
    """30/360 as YEARFRAC and the coupon functions count it: a month-end 31st is tested before
    February, which becomes the 30th in the end date too if both dates are its last day."""
    first, last = start.day, end.day
    if last == 31 and first >= 30:
        last = 30
    if first == 31:
        first = 30
    if _last_of_february(start):
        first = 30
        if _last_of_february(end):
            last = 30
    return (end.year - start.year) * 360 + (end.month - start.month) * 30 + last - first


def _last_of_february(date: dt.date) -> bool:
    return date.month == 2 and date.day == calendar.monthrange(date.year, 2)[1]


@function("DAYS360", kind="scalar")
def days360_(start: Scalar, end: Scalar, method: Scalar = False) -> float:
    european = bool(to_number(method))
    return float(days360(_date(start), _date(end), european))


def _leap(year_: int) -> bool:
    return calendar.isleap(year_)


@function("YEARFRAC", kind="scalar")
def yearfrac(start: Scalar, end: Scalar, basis: Scalar = 0) -> float:
    return year_fraction(_date(start), _date(end), to_int(basis))


def year_fraction(start: dt.date, end: dt.date, basis: int) -> float:
    if start > end:
        start, end = end, start
    span = (end - start).days
    match basis:
        case 0:
            return bond_days360(start, end) / 360
        case 1:
            return span / actual_year_length(start, end)
        case 2:
            return span / 360
        case 3:
            return span / 365
        case 4:
            return days360(start, end, european=True) / 360
    raise FormulaError(NUM)


def actual_year_length(start: dt.date, end: dt.date) -> float:
    if start.year == end.year:
        return 366 if _leap(start.year) else 365
    anniversary = (
        start.replace(year=start.year + 1)
        if not (start.month == 2 and start.day == 29)
        else dt.date(start.year + 1, 3, 1)
    )
    if end <= anniversary:
        february = (_leap(start.year) and start <= dt.date(start.year, 2, 29)) or (
            _leap(end.year) and end >= dt.date(end.year, 2, 29)
        )
        return 366 if february else 365
    years = range(start.year, end.year + 1)
    return sum(366 if _leap(y) else 365 for y in years) / len(years)


@function("DATEDIF", kind="scalar")
def datedif(start: Scalar, end: Scalar, unit: Scalar) -> float:
    first, last = _date(start), _date(end)
    if first > last:
        raise FormulaError(NUM)
    months = (last.year - first.year) * 12 + last.month - first.month - (last.day < first.day)
    match to_text(unit).upper():
        case "Y":
            return float(months // 12)
        case "M":
            return float(months)
        case "D":
            return float((last - first).days)
        case "YM":
            return float(months % 12)
        case "MD":
            if last.day >= first.day:
                return float(last.day - first.day)
            previous = add_months(last.replace(day=1), -1)
            return float(
                last.day + calendar.monthrange(previous.year, previous.month)[1] - first.day
            )
        case "YD":
            return float(_days_in_year_cycle(first, last))
    raise FormulaError(NUM)


def _days_in_year_cycle(first: dt.date, last: dt.date) -> int:
    """DATEDIF "YD": Excel puts the end's month and day into the first year it can be reached
    from, except from 29 February to 30 March of a leap year, where it counts from the last
    anniversary."""
    if calendar.isleap(last.year) and (2, 29) <= (last.month, last.day) <= (3, 30):
        year = last.year - ((last.month, last.day) < (first.month, first.day))
        day = min(first.day, calendar.monthrange(year, first.month)[1])
        return (last - dt.date(year, first.month, day)).days
    year = first.year + ((last.month, last.day) < (first.month, first.day))
    day = min(last.day, calendar.monthrange(year, last.month)[1])
    return (dt.date(year, last.month, day) - first).days


_WEEK_START = {1: 6, 2: 0, **{n: n - 11 for n in range(11, 18)}}


@function("WEEKDAY", kind="scalar")
def weekday(serial: Scalar, kind: Scalar = 1) -> float:
    days = serial_day(to_number(serial))
    if not is_serial(days):
        raise FormulaError(NUM)
    day_index = (day_of_week(days) - 1) % 7  # Excel's weekdays are those of its own calendar
    match to_int(kind):
        case 1:
            return float((day_index + 1) % 7 + 1)
        case 2:
            return float(day_index + 1)
        case 3:
            return float(day_index)
        case n if 11 <= n <= 17:
            return float((day_index - (n - 11)) % 7 + 1)
    raise FormulaError(NUM)


@function("WEEKNUM", kind="scalar", omitted={1: 1})
def weeknum(serial: Scalar, kind: Scalar = 1) -> float:
    date = _date(serial)
    if date.year == 1900:
        raise UncalculableError("week numbers in 1900, whose calendar Excel shifts")
    system = to_int(kind)
    if system == 21:
        return float(date.isocalendar().week)
    if system not in _WEEK_START:
        raise FormulaError(NUM)
    first = dt.date(date.year, 1, 1)
    offset = (first.weekday() - _WEEK_START[system]) % 7
    return float((date.timetuple().tm_yday - 1 + offset) // 7 + 1)


@function("ISOWEEKNUM", kind="scalar")
def isoweeknum(serial: Scalar) -> float:
    date = _date(serial)
    if date.year == 1900:
        raise UncalculableError("week numbers in 1900, whose calendar Excel shifts")
    return float(date.isocalendar().week)


_WEEKENDS = {
    1: "0000011", 2: "1000001", 3: "1100000", 4: "0110000", 5: "0011000", 6: "0001100",
    7: "0000110", 11: "0000001", 12: "1000000", 13: "0100000", 14: "0010000",
    15: "0001000", 16: "0000100", 17: "0000010",
}  # fmt: skip


def _weekend_mask(weekend: Value, error: ExcelError) -> str:
    """``error`` replaces any error value given for the weekend."""
    value = scalar(weekend)
    if isinstance(value, ExcelError):
        raise FormulaError(error)
    if isinstance(value, str):
        if len(value) != 7 or set(value) - {"0", "1"}:
            raise FormulaError(VALUE)
        return value
    code = to_int(value)
    if code not in _WEEKENDS:
        raise FormulaError(NUM)
    return _WEEKENDS[code]


def _holidays(value: Value) -> set[int]:
    found: set[int] = set()
    for item in flat([value]):
        if item is None:
            continue
        if isinstance(item, bool):
            raise FormulaError(VALUE)
        day = math.floor(to_number(item))
        if not is_serial(day):
            raise FormulaError(NUM)
        found.add(day)
    return found


def _working(serial: int, mask: str, holidays: set[int]) -> bool:
    return mask[serial_to_date(serial).weekday()] == "0" and serial not in holidays


def _networkdays(start: Scalar, end: Scalar, mask: str, holidays: Value) -> float:
    first, last = math.floor(to_number(start)), math.floor(to_number(end))
    skipped = _holidays(holidays)
    sign = 1
    if first > last:
        first, last, sign = last, first, -1
    if first < 0:
        raise FormulaError(NUM)
    if last - first > _MAX_STEPS:
        raise UncalculableError("date range too long")
    if isinstance(holidays, Grid):
        return float(sign * sum(_working(n, mask, skipped) for n in range(first, last + 1)))
    # Excel takes off a single holiday, unlike a list, when it is not on a Saturday or Sunday,
    # whatever days the weekend has.
    days = sum(_working(n, mask, set()) for n in range(first, last + 1))
    taken = sum(_working(n, _WEEKENDS[1], set()) for n in skipped if first <= n <= last)
    return float(sign * (days - taken))


def _workday(start: int, count: int, mask: str, skipped: set[int]) -> float:
    current, remaining = start, count
    serial_to_date(start)
    step = 1 if remaining >= 0 else -1
    if abs(remaining) > _MAX_STEPS:
        raise UncalculableError("date range too long")
    while remaining:
        current += step
        if _working(current, mask, skipped):
            remaining -= step
    serial_to_date(current)
    return float(current)


@function("NETWORKDAYS", cost=per_day(0, 1, 0.5))
def networkdays(start: Scalar, end: Scalar, holidays: Value = None) -> float:
    return _networkdays(start, end, _WEEKENDS[1], holidays)


@function("NETWORKDAYS.INTL", kind="raw", cost=per_day(0, 1, 0.5), omitted={2: 1})
def networkdays_intl(
    start: Scalar, end: Scalar, weekend: Value = 1, holidays: Value = None
) -> float:
    return _networkdays(start, end, _weekend_mask(weekend, VALUE), holidays)


def _unmoved(start: int) -> float:
    """The start of a WORKDAY of no days, for which Excel does not look at the other arguments."""
    serial_to_date(start)
    return float(start)


@function("WORKDAY", kind="raw", cost=per_count(1, 0.5))
def workday(start: Scalar, count: Scalar, holidays: Value = None) -> float:
    first, days = math.floor(to_number(start)), math.floor(to_number(count))
    if days == 0:
        return _unmoved(first)
    return _workday(first, days, _WEEKENDS[1], _holidays(holidays))


@function("WORKDAY.INTL", kind="raw", cost=per_count(1, 0.5), omitted={2: 1})
def workday_intl(start: Scalar, count: Scalar, weekend: Value = 1, holidays: Value = None) -> float:
    # Excel looks at the other arguments first; NETWORKDAYS.INTL at the weekend.
    first, days = math.floor(to_number(start)), math.floor(to_number(count))
    if days == 0:
        return _unmoved(first)
    skipped = _holidays(holidays)
    mask = _weekend_mask(weekend, NUM)
    if mask == "1111111":
        raise FormulaError(VALUE)
    return _workday(first, days, mask, skipped)
