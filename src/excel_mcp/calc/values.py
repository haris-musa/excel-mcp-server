"""The value model of the calculator and Excel's coercion rules."""

import datetime as dt
import re
import sys
from dataclasses import dataclass
from decimal import ROUND_DOWN, Context, Decimal
from typing import Any, TypeGuard

from excel_mcp.calc.dateparts import calendar_shift, is_serial, serial_day
from excel_mcp.calc.moment_text import read_date_time, read_time
from excel_mcp.digits import ascii_digits
from excel_mcp.number_text import read_number
from excel_mcp.refs import MAX_COLUMN, MAX_ROW

DATE_ORIGIN = dt.date(1899, 12, 30)
_MAX_PLAIN_LENGTH = 20
_FIRST_15_DIGITS = Context(prec=15, rounding=ROUND_DOWN)


@dataclass(frozen=True)
class ExcelError:
    code: str

    def __str__(self) -> str:
        return self.code


DIV0 = ExcelError("#DIV/0!")
NA = ExcelError("#N/A")
VALUE = ExcelError("#VALUE!")
REF = ExcelError("#REF!")
NAME = ExcelError("#NAME?")
NUM = ExcelError("#NUM!")
NULL = ExcelError("#NULL!")
CALC = ExcelError("#CALC!")
ERRORS = {e.code: e for e in (DIV0, NA, VALUE, REF, NAME, NUM, NULL, CALC)}
ERROR_NUMBERS = {
    "#NULL!": 1,
    "#DIV/0!": 2,
    "#VALUE!": 3,
    "#REF!": 4,
    "#NAME?": 5,
    "#NUM!": 6,
    "#N/A": 7,
}

Scalar = float | int | str | bool | None | ExcelError


class Grid:
    """A rectangle of values: a range reference or an array result."""

    # Whether only the used part of whole columns or rows is held.
    clipped_rows = False
    clipped_cols = False

    def __init__(self, rows: list[list[Any]]) -> None:
        self.rows = rows

    @property
    def height(self) -> int:
        return len(self.rows)

    @property
    def width(self) -> int:
        return len(self.rows[0]) if self.rows else 0

    @property
    def total_rows(self) -> int:
        """The rows of the array itself: a whole column has them all, used or not."""
        return MAX_ROW if self.clipped_rows else self.height

    @property
    def total_cols(self) -> int:
        return MAX_COLUMN if self.clipped_cols else self.width

    @property
    def clipped(self) -> bool:
        return self.clipped_rows or self.clipped_cols

    def at(self, row: int, col: int) -> Scalar:
        """The value at a position within the total size."""
        if row < self.height and col < self.width:
            return self.rows[row][col]
        return self.beyond(row, col)

    def beyond(self, row: int, col: int) -> Scalar:
        """The value after the lines that are held: a blank cell."""
        return None

    def flat(self) -> list["Value"]:
        return [value for row in self.rows for value in row]

    def columns(self) -> list[list["Value"]]:
        return [list(column) for column in zip(*self.rows, strict=True)]


class RefGrid(Grid):
    """A grid read from the sheet, which remembers where it came from."""

    def __init__(
        self,
        rows: list[list["Value"]],
        top: int,
        left: int,
        sheets: int,
        clipped_rows: bool = False,
        clipped_cols: bool = False,
        sheet: str | None = None,
    ) -> None:
        super().__init__(rows)
        self.sheet = sheet  # the title of the one sheet it was read from
        self.clipped_rows = clipped_rows
        self.clipped_cols = clipped_cols
        self.top = top
        self.left = left
        self.sheets = sheets


Value = Scalar | Grid


class FormulaError(Exception):
    """Evaluation produced an Excel error value."""

    def __init__(self, error: ExcelError) -> None:
        super().__init__(error.code)
        self.error = error


class UncalculableError(Exception):
    """The calculator cannot reproduce Excel's result, so the cell is left out."""


MAX_TEXT = 32_767  # characters in a cell, as in Excel
MAX_ARRAY_CELLS = 100_000
MAX_PERIODS = 10_000  # iterations of the depreciation and cumulative loan functions


def check_periods(count: float) -> None:
    if count > MAX_PERIODS:
        raise UncalculableError("too many periods")


def check_array_size(height: int, width: int) -> None:
    """Refuse an array result before it is built."""
    if height * width > MAX_ARRAY_CELLS:
        raise UncalculableError("array too large")


def number_literal(text: str) -> float:
    """A number typed in a formula or coerced from text: Excel keeps its first 15 digits."""
    return flush(float(_FIRST_15_DIGITS.create_decimal(text)))


def plain_number(text: str) -> float | None:
    """The number written in text such as ``-1.5E+3``; None where Excel reads no number.

    Excel keeps the first 15 digits, and takes no text beyond these magnitudes for a number.
    """
    digits = _FIRST_15_DIGITS.create_decimal(text)
    number = float(digits)
    in_range = 1e-309 <= abs(number) < 1e308
    if not in_range and (digits != 0 or not -309 <= digits.as_tuple().exponent <= 307):  # pyright: ignore[reportOperatorIssue]
        return None
    return flush(number)


def flush(number: float) -> float:
    """Excel's multiplication and division give 0 for a result below the smallest normal
    double, and never -0. Addition, subtraction and most functions keep such results."""
    return 0.0 if abs(number) < sys.float_info.min else number


def is_number(value: object) -> TypeGuard[int | float]:
    return isinstance(value, int | float) and not isinstance(value, bool)


def scalar(value: Value) -> Scalar:
    """The value itself, or the only cell of a 1x1 grid."""
    if isinstance(value, Grid):
        if value.height != 1 or value.width != 1:
            raise UncalculableError("range where a single value is expected")
        return value.rows[0][0]  # pyright: ignore[reportReturnType]
    return value


def single_cell(value: Value) -> Value:
    """A reference to one cell as its value: Excel does not take it for an array."""
    if isinstance(value, RefGrid) and value.total_rows == value.total_cols == 1:
        return value.rows[0][0]
    return value


def legacy_item(grid: Grid, row: int, col: int) -> Scalar:
    """What a legacy array formula gives the cell ``row`` rows below and ``col`` columns right of
    its first one: a single row or column is repeated, and any other array that is smaller
    leaves #N/A."""
    line = 0 if grid.total_rows == 1 else row
    place = 0 if grid.total_cols == 1 else col
    held = line < grid.total_rows and place < grid.total_cols
    return grid.at(line, place) if held else NA


def serial_to_date(serial: float) -> dt.date:
    days = serial_day(serial)
    if not is_serial(days):
        raise FormulaError(NUM)
    days += calendar_shift()
    if days < 61:
        # Excel's 1900 leap-year bug: serial 0 is "January 0" and 60 the non-existent 29 February.
        raise UncalculableError("dates before 1900-03-01")
    return DATE_ORIGIN + dt.timedelta(days=days)


def date_to_serial(date: dt.date) -> int:
    if date < dt.date(1900, 3, 1):
        raise UncalculableError("dates before 1900-03-01")
    return (date - DATE_ORIGIN).days - calendar_shift()


# Each pattern reads a run of digits one way only, so a failed match takes linear time.
_DATE_TEXT = re.compile(
    r"\d\s*[/-]\s*\d|(?i:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s*\d|\d\s*(?i:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)",
    re.ASCII,
)


def _leading_letters(name: str) -> str:
    """The first three letters of ``name`` or more, as Excel reads a month: Janu, Septem."""
    rest = name[3:]
    return name[:3] + "".join(f"(?:{letter}" for letter in rest) + ")?" * len(rest)


_MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august")
_MONTHS += ("september", "october", "november", "december")
_MONTH = f"(?:{'|'.join(_leading_letters(name) for name in _MONTHS)})"
_DAY_OR_YEAR = r"(?:\d{1,2}|(?:19|[2-9]\d)\d\d)"  # Excel's years are 1900 to 9999
# 10-Dec-2026, 10/Dec or Dec-2026. It has to be the whole text, so that words and codes such as
# 3-marketing and 10-DEC-A stay text.
_JOINED_DATE = re.compile(
    rf"(?:{_DAY_OR_YEAR}\s*[/-]\s*{_MONTH}(?:\s*[/-]\s*{_DAY_OR_YEAR})?"
    rf"|{_MONTH}\s*[/-]\s*{_DAY_OR_YEAR})",
    re.ASCII | re.IGNORECASE,
)
# A month name and a time, with nothing else but numbers and separators: 1 PM, 10-Dec-2026.
_NAMED_DATE_AND_TIME = re.compile(
    rf"(?=.*{_MONTH})(?=.*\d *(?::| [AP]))(?:[\d\s,/:.-]|{_MONTH}|(?<= )[AP]M?)+",
    re.ASCII | re.IGNORECASE,
)


MAX_DATE_TEXT = 255  # Excel reads no longer text as a date


def parse_number(text: str) -> float | None:
    """Excel's conversion of text to a number, or None when it is not one."""
    text = ascii_digits(text)
    body = text.strip()
    if not body:
        return None
    if (reading := read_number(body)) is not None:
        return plain_number(str(reading.number))
    return _parse_moment(text)


def parse_moment(text: str) -> float | None:
    """The serial of text that shows a date or time, or None. A number shows neither."""
    text = ascii_digits(text)
    body = text.strip()
    if not body or read_number(body) is not None:
        return None
    return _parse_moment(text)


def _parse_moment(text: str) -> float | None:
    if len(text) > MAX_DATE_TEXT:
        return None
    body = text.strip(" ")
    if (time := read_time(body)) is not None:
        return time
    if (moment := read_date_time(body)) is not None:
        date, time = moment
        day = date_to_serial(date)
        return day + time if day >= 0 else None
    if (
        _DATE_TEXT.search(text)
        or _JOINED_DATE.fullmatch(text.strip())
        or _NAMED_DATE_AND_TIME.fullmatch(text)
    ):
        raise UncalculableError("text that Excel may read as a date")
    return None


def to_number(value: Value) -> float:
    value = scalar(value)
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, int | float):
        return value
    if value is None:
        return 0.0
    if isinstance(value, ExcelError):
        raise FormulaError(value)
    number = parse_number(value)
    if number is None:
        raise FormulaError(VALUE)
    return number


def to_int(value: Value) -> int:
    """Truncate toward zero like Excel does for integer arguments."""
    return int(to_number(value))


def to_bool(value: Value) -> bool:
    value = scalar(value)
    if isinstance(value, str):
        match value.upper():
            case "TRUE":
                return True
            case "FALSE":
                return False
        raise FormulaError(VALUE)
    if isinstance(value, ExcelError):
        raise FormulaError(value)
    return bool(value)


def number_text(number: float) -> str:
    """Excel's General text for a number: 15 significant digits, in E notation when long."""
    if abs(number) < sys.float_info.min:
        return "0"
    digits = Decimal(f"{number:.15g}")
    fixed = f"{abs(digits):f}"
    if "." in fixed:
        fixed = fixed.rstrip("0").rstrip(".")
    if len(fixed) <= _MAX_PLAIN_LENGTH:
        return ("-" if number < 0 else "") + fixed
    mantissa, _, exponent = f"{abs(digits):.14E}".partition("E")
    mantissa = mantissa.rstrip("0").rstrip(".")
    sign = "-" if number < 0 else ""
    return f"{sign}{mantissa}E{exponent[0]}{exponent[1:].lstrip('0').rjust(2, '0')}"


def to_text(value: Value) -> str:
    value = scalar(value)
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int | float):
        return number_text(value)
    if isinstance(value, ExcelError):
        raise FormulaError(value)
    return value


def type_rank(value: Scalar) -> int:
    if isinstance(value, bool):
        return 2
    return 1 if isinstance(value, str) else 0


def compare(left: Scalar, right: Scalar) -> int:
    """Order two values like Excel: numbers, then text (case-blind), then booleans."""
    if left is None:
        left = _blank_like(right)
    if right is None:
        right = _blank_like(left)
    if type_rank(left) != type_rank(right):
        return -1 if type_rank(left) < type_rank(right) else 1
    if isinstance(left, str) and isinstance(right, str):
        left, right = left.casefold(), right.casefold()
    elif isinstance(left, float | int) and not isinstance(left, bool):
        # Excel compares numbers at 15 significant digits: 0.1+0.2 equals 0.3.
        left, right = float(f"{left:.15g}"), float(f"{right:.15g}")
    return (left > right) - (left < right)  # pyright: ignore[reportOperatorIssue]


def _blank_like(other: Scalar) -> Scalar:
    if isinstance(other, str):
        return ""
    return False if isinstance(other, bool) else 0
