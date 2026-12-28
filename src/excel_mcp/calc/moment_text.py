"""Text that Excel reads as a date, a time or both, as recorded from Excel.

Dates are read year first only (``2026-12-28``, ``2026/12/28``): what other orders and month
names mean depends on the language and region of the Excel that opens the file.
"""

import datetime as dt
import re

_PART = r"(\d\d?|[1-9]\d{2,3})"  # up to 9999, with a leading zero only in two digits
_TIME = re.compile(
    rf"{_PART}(?: *: *{_PART})?(?: *: *{_PART})?"
    r"(?: *\. *(?P<fraction>\d+))?(?: +(?P<half>[AP])M?\.?| *(?P<end>:|(?(fraction)(?!)|\.)))?",
    re.ASCII | re.IGNORECASE,
)
_DATE = r"(\d{4}) *[-/] *(\d\d?) *[-/] *(\d\d?)"
_DATE_FIRST = re.compile(rf"{_DATE}(?: +(?P<time>.+))?", re.ASCII)
_DATE_LAST = re.compile(rf"(?P<time>.*[^ :.]) +{_DATE}", re.ASCII)


def read_time(text: str) -> float | None:
    """The time in ``text`` as a part of a day, or as more than a day from 24:00."""
    match = _TIME.fullmatch(text)
    if match is None:
        return None
    parts = [int(part) for part in match.group(1, 2, 3) if part]
    if len(parts) == 1 and (match["fraction"] or not (match["half"] or match["end"] == ":")):
        return None
    if match["fraction"] and len(parts) < 3:
        parts.insert(0, 0)  # 30:15.5 is minutes and seconds
    hours, minutes, seconds = parts + [0] * (3 - len(parts))
    beyond = (hours > 23) + (minutes > 59) + (seconds > 59)
    if match["half"]:
        if beyond or hours > 12:
            return None
        hours = hours % 12 + (12 if match["half"] in "Pp" else 0)
    elif beyond > 1:
        return None
    fraction = _milliseconds(match["fraction"] or "") / 1000
    return ((hours * 60 + minutes) * 60 + (seconds + fraction)) / 86_400


def read_date_time(text: str) -> tuple[dt.date, float] | None:
    """The date in ``text`` and the time before or after it, 0 if there is none."""
    match = _DATE_FIRST.fullmatch(text) or _DATE_LAST.fullmatch(text)
    if match is None:
        return None
    time = read_time(match["time"]) if match["time"] else 0.0
    if time is None:
        return None
    first = 2 if match.re is _DATE_LAST else 1
    try:
        return dt.date(*(int(part) for part in match.group(first, first + 1, first + 2))), time
    except ValueError:
        return None


def _milliseconds(fraction: str) -> int:
    """Excel rounds a second to three decimals, half up."""
    digits = fraction[:4].ljust(4, "0")
    return int(digits[:3]) + (digits[3] >= "5")
