"""Cells that openpyxl reads as something else than they hold.

Excel counts 29 February 1900, a day that never was, as serial number 60, and a cell with a date
format can hold a number past the year 9999. openpyxl reads the first as 28 February and the
second as the error #VALUE!, and saves them as that. Here such a cell holds its number.

A formula that gave "" has a text result without characters. openpyxl does not tell it from a
formula that is marked as text but has no result, which versions up to 2.6.6 left in large sheets.
Here only the first keeps the type "str".
"""

import datetime as dt
from typing import Any

import openpyxl.worksheet._reader as sheet_reader
from openpyxl.utils.datetime import WINDOWS_EPOCH, from_excel
from openpyxl.worksheet._reader import VALUE_TAG

Moment = dt.datetime | dt.time | dt.timedelta

_parse_cell = sheet_reader.WorkSheetParser.parse_cell


def from_serial(
    serial: float, epoch: dt.datetime = WINDOWS_EPOCH, timedelta: bool = False
) -> Moment | float:
    """The date, time or (``timedelta``) duration of a serial number, or the number itself if
    there is none."""
    if epoch == WINDOWS_EPOCH and 60 <= serial < 61 and not timedelta:
        return serial
    try:
        return from_excel(serial, epoch, timedelta=timedelta)  # pyright: ignore[reportReturnType]
    except OverflowError:
        return serial


def _parsed(self: Any, element: Any) -> dict[str, Any]:
    cell = _parse_cell(self, element)
    kind = cell["data_type"]
    if kind == "d":
        if isinstance(cell["value"], int | float):
            cell["data_type"] = "n"
    elif kind == "str" and element.find(VALUE_TAG) is None:
        cell["data_type"] = "n"
    return cell


def install() -> None:
    """Make openpyxl read cells this way. Safe to call again."""
    sheet_reader.from_excel = from_serial  # pyright: ignore[reportAttributeAccessIssue]
    sheet_reader.WorkSheetParser.parse_cell = _parsed
