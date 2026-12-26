"""Conversion between JSON cell values and openpyxl cell values.

Dates travel as ISO 8601 strings in both directions: reading returns
``"2026-01-31"`` or ``"2026-01-31T09:30:00"``, and writing a string in exactly
that form stores a real Excel date.
"""

import datetime as dt
import re
from collections.abc import Iterable
from decimal import Decimal

from openpyxl.cell.cell import Cell
from openpyxl.cell.rich_text import CellRichText
from openpyxl.worksheet.formula import ArrayFormula

from excel_mcp.digits import ascii_digits
from excel_mcp.errors import InvalidArgumentError
from excel_mcp.formulas import storable_formula
from excel_mcp.number_text import number_value, read_number

CellValue = str | int | float | bool | None

# ASCII digits only: Python's \d also matches digits that Excel and fromisoformat do not read.
_ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}", re.ASCII)
_ISO_DATETIME = re.compile(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d+)?)?", re.ASCII)

FIRST_YEAR = 1900  # Excel stores earlier dates as text; it has no serial numbers for them.
DATE_FORMAT = "yyyy-mm-dd"
DATETIME_FORMAT = "yyyy-mm-dd hh:mm:ss"


def plain_value(value: object) -> object:
    """Compare and calculate with the text of a cell, but keep its runs when moving it."""
    return str(value) if isinstance(value, CellRichText) else value


def text_length(value: object) -> int:
    """Count characters, not the number of runs in a rich string."""
    if isinstance(value, CellRichText):
        return sum(len(str(run)) for run in value)
    return len(value) if isinstance(value, str) else 0


def to_json(value: object) -> CellValue:
    """Convert a value read from openpyxl to a JSON-friendly value."""
    match value:
        case None | bool() | int() | float() | str():
            return value
        case dt.datetime() if value.time() == dt.time():
            return value.date().isoformat()
        case dt.datetime() | dt.date() | dt.time():
            return value.isoformat()
        case dt.timedelta():
            return value.total_seconds()
        case Decimal():
            return float(value)
        case ArrayFormula():
            return str(value.text)
        case _:
            return str(value)


def to_cell(value: CellValue, sheet_names: Iterable[str]) -> CellValue | dt.date | dt.datetime:
    """Convert a JSON value to what openpyxl should store.

    Strings starting with ``=`` are formulas and must pass the safety policy for
    a workbook with ``sheet_names``.
    """
    if not isinstance(value, str):
        return value
    if value.startswith("="):
        return storable_formula(value, sheet_names)
    try:
        if _ISO_DATE.fullmatch(value):
            moment = dt.date.fromisoformat(value)
        elif _ISO_DATETIME.fullmatch(value):
            moment = dt.datetime.fromisoformat(value)
        else:
            return value
    except ValueError:
        raise InvalidArgumentError(f"{value!r} looks like a date but is not valid.") from None
    return moment if moment.year >= FIRST_YEAR else value


def store_value(cell: Cell, value: CellValue) -> None:
    """Store a computed value, keeping text as text even if it starts with '='."""
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def date_number_format(value: object) -> str | None:
    """The number format to apply so a written date displays as a date."""
    if isinstance(value, dt.datetime):
        return DATETIME_FORMAT
    if isinstance(value, dt.date):
        return DATE_FORMAT
    return None


def parse_iso_date(text: str) -> dt.date | None:
    """The date written as ``2026-01-31``, or None if Excel keeps ``text`` as text."""
    if not _ISO_DATE.fullmatch(text):
        return None
    try:
        date = dt.date.fromisoformat(text)
    except ValueError:
        raise InvalidArgumentError(f"{text!r} looks like a date but is not valid.") from None
    return date if date.year >= FIRST_YEAR else None


def typed_value(
    text: str, sheet_names: Iterable[str]
) -> tuple[CellValue | dt.date | dt.datetime, str | None]:
    """What Excel stores when ``text`` is typed into a General cell, and the format it applies.

    Numbers in the forms Excel reads (see number_text), TRUE/FALSE, ISO dates and
    formulas become values; anything else stays text. Like Excel, it reads the native digits
    of scripts such as Arabic or Devanagari as digits.
    """
    if text.startswith("="):
        return to_cell(text, sheet_names), None
    folded = ascii_digits(text)
    stripped = folded.strip()
    if stripped.upper() in ("TRUE", "FALSE"):
        return stripped.upper() == "TRUE", None
    if (reading := read_number(stripped)) is not None:
        return number_value(reading), reading.number_format
    value = to_cell(folded, sheet_names)
    return (text, None) if value == folded else (value, date_number_format(value))
