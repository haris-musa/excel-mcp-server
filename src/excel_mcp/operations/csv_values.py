"""What a CSV field becomes in a cell.

Fields are never formulas. A number, TRUE/FALSE or a date becomes a value; everything else,
including text that starts with '=', '+' or '@', stays text.
"""

import datetime as dt
import re
from typing import Literal

from excel_mcp.digits import ascii_digits
from excel_mcp.number_text import number_value, read_number
from excel_mcp.values import CellValue, date_number_format

DateOrder = Literal["ymd", "dmy", "mdy"]

_ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}", re.ASCII)
_ISO_DATETIME = re.compile(r"\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?", re.ASCII)
_NUMERIC_DATE = re.compile(r"(\d{1,2})([/.-])(\d{1,2})\2(\d{4})", re.ASCII)
_LEADING_ZERO = re.compile(r"(?<![\d.,])0\d", re.ASCII)
_EXCEL_PRECISION = 15

Typed = tuple[CellValue | dt.date | dt.datetime, str | None]


def typed_field(text: str, decimal: str, date_order: DateOrder) -> Typed:
    """The value and number format for ``text``; other text is returned as it is."""
    stripped = ascii_digits(text).strip()
    if stripped.upper() in ("TRUE", "FALSE"):
        return stripped.upper() == "TRUE", None
    if (number := _number(stripped, decimal)) is not None:
        return number
    if (moment := _moment(stripped, date_order)) is not None:
        return moment, date_number_format(moment)
    return text, None


def _number(text: str, decimal: str) -> Typed | None:
    """A number as Excel reads it, except that text of digits Excel would alter stays text.

    That is leading zeros ('007') and more than 15 digits, which Excel rounds. A leading '+'
    also stays text, as every field that starts like a formula does.
    """
    mantissa = re.split("[eE]", text, maxsplit=1)[0]
    if text.startswith("+") or _LEADING_ZERO.search(mantissa):
        return None
    if sum(c.isdigit() for c in mantissa) > _EXCEL_PRECISION:
        return None
    reading = read_number(text, decimal)
    return None if reading is None else (number_value(reading), reading.number_format)


def _moment(text: str, date_order: DateOrder) -> dt.date | dt.datetime | None:
    """A date as ISO 8601, or numeric 31/12/2026 only in the order the caller names."""
    try:
        if _ISO_DATE.fullmatch(text):
            moment = dt.date.fromisoformat(text)
        elif _ISO_DATETIME.fullmatch(text):
            moment = dt.datetime.fromisoformat(text)
        elif date_order != "ymd" and (parts := _NUMERIC_DATE.fullmatch(text)):
            first, second = int(parts[1]), int(parts[3])
            day, month = (first, second) if date_order == "dmy" else (second, first)
            moment = dt.date(int(parts[4]), month, day)
        else:
            return None
    except ValueError:
        return None
    return moment if moment.year >= 1900 else None
