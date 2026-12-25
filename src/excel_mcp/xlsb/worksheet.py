"""The cells of an .xlsb worksheet, streamed like those of openpyxl's read-only worksheets."""

import math
import struct
from collections.abc import Iterator
from typing import IO, TYPE_CHECKING, NamedTuple

from openpyxl.cell.read_only import EMPTY_CELL
from openpyxl.styles.numbers import is_date_format, is_timedelta_format
from openpyxl.utils.datetime import from_excel
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

from excel_mcp.refs import MAX_COLUMN, MAX_ROW
from excel_mcp.xlsb.records import DamagedError, Fields, read_records

if TYPE_CHECKING:
    from excel_mcp.xlsb.workbook import BinaryWorkbook

_ROW = 0
_BLANK = 1
_RK = 2
_SHARED_TEXT = 7
_RICH_TEXT = 62
# A formula cell is its result, followed by the compiled formula, which is not read.
_ERRORS = {3, 11}
_BOOLEANS = {4, 10}
_NUMBERS = {5, 9}
_TEXTS = {6, 8}
_CELLS = {_BLANK, _RK, _SHARED_TEXT, _RICH_TEXT} | _ERRORS | _BOOLEANS | _NUMBERS | _TEXTS
# Records 12 to 18 are cells 1 to 7 without their column: they stand right of the cell before.
# [MS-XLSB] does not list them, but Excel reads them and some other programs write them.
_SHORT_FORMS = {12: 1, 13: 2, 14: 3, 15: 4, 16: 5, 17: 6, 18: 7}
# LibreOffice takes this for a short rich text, but Excel refuses a file that has one.
_UNKNOWN_CELL = 61
_BEGIN_SHEET = b"\x81\x01\x00"  # record 129 without data
_END_OF_CELLS = {130, 146}

_ERROR_TEXTS = {
    0x00: "#NULL!",
    0x07: "#DIV/0!",
    0x0F: "#VALUE!",
    0x17: "#REF!",
    0x1D: "#NAME?",
    0x24: "#NUM!",
    0x2A: "#N/A",
    0x2B: "#GETTING_DATA",
}
_STYLE_BITS = 0xFFFFFF


class CellFormat(NamedTuple):
    """A number format and what its numbers are."""

    code: str
    is_date: bool
    is_elapsed: bool

    @classmethod
    def of(cls, code: str) -> "CellFormat":
        return cls(code, is_date_format(code), is_timedelta_format(code))


class BinaryCell(NamedTuple):
    """What the readers use of openpyxl's ReadOnlyCell."""

    row: int
    column: int
    value: object
    data_type: str
    number_format: str


class BinaryWorksheet(ReadOnlyWorksheet):
    """A worksheet whose formula cells hold the results that were saved with them."""

    def __init__(
        self, workbook: "BinaryWorkbook", title: str, part: str, strings: list[str]
    ) -> None:
        self._book = workbook
        self._part = part
        self._strings = strings
        super().__init__(workbook, title, part, strings)

    def _get_source(self) -> IO[bytes]:
        return self._book.archive.open(self._part)

    def _get_size(self) -> None:
        """Leave the size unknown, as the used range is counted from the cells."""
        with self._get_source() as source:
            if source.read(len(_BEGIN_SHEET)) != _BEGIN_SHEET:
                raise DamagedError(f"sheet {self.title!r} is not in the binary format")

    def stored_values(self) -> Iterator[tuple[int, int, object]]:
        """The cells that hold a value as (row, column, value), without filling the gaps."""
        for _, cells in self._rows(1, MAX_ROW):
            for cell in cells:
                if cell.value is not None:
                    yield cell.row, cell.column, cell.value

    def _cells_by_row(
        self,
        min_col: int,
        min_row: int,
        max_col: int | None,
        max_row: int | None,
        values_only: bool = False,
    ) -> Iterator[tuple[object, ...]]:
        filler = None if values_only else EMPTY_CELL
        empty = (filler,) * (max_col - min_col + 1 if max_col else 0)
        expected = min_row
        for number, cells in self._rows(min_row, max_row or MAX_ROW):
            yield from (empty for _ in range(expected, number))
            expected = number + 1
            last = max_col or (cells[-1].column if cells else 0)
            line: list[object] = [filler] * (last - min_col + 1)
            for cell in cells:
                if min_col <= cell.column <= last:
                    line[cell.column - min_col] = cell.value if values_only else cell
            yield tuple(line)

    def _rows(self, first: int, last: int) -> Iterator[tuple[int, list[BinaryCell]]]:
        """The stored rows from ``first`` to ``last``; only their cells are decoded."""
        row, cells = 0, []
        with self._get_source() as source:
            for kind, data in read_records(source):
                if kind == _ROW:
                    if row >= first:
                        yield row, cells
                    previous, row, cells = row, Fields(data).uint32() + 1, []
                    if not previous < row <= MAX_ROW:
                        raise DamagedError(f"row {row} is out of order")
                    if row > last:
                        return
                elif kind in _END_OF_CELLS:
                    if row >= first:
                        yield row, cells
                    return
                elif kind == _UNKNOWN_CELL:
                    raise DamagedError(f"a cell of row {row} has an unknown form, record {kind}")
                elif (kind in _CELLS or kind in _SHORT_FORMS) and row >= first:
                    cells.append(self._cell(row, cells[-1].column if cells else 0, kind, data))
        raise DamagedError("the cells of a sheet are cut off")

    def _cell(self, row: int, previous: int, kind: int, data: bytes) -> BinaryCell:
        """Decode a cell; ``previous`` is the column of the one before it, 0 if there is none."""
        fields = Fields(data)
        if kind in _SHORT_FORMS:
            kind = _SHORT_FORMS[kind]
            column = max(previous, 1) + 1  # at the start of a row, Excel puts it in column B
        else:
            column = fields.uint32() + 1
        if not previous < column <= MAX_COLUMN:
            raise DamagedError(f"column {column} of row {row} is out of order")
        style = fields.uint32() & _STYLE_BITS
        if style >= len(self._book.formats):
            raise DamagedError(f"cell format {style} does not exist")
        cell_format = self._book.formats[style]
        value, data_type = self._value(kind, fields)
        if data_type == "n" and cell_format.is_date:
            value, data_type = self._moment(value, cell_format.is_elapsed)
        return BinaryCell(row, column, value, data_type, cell_format.code)

    def _value(self, kind: int, fields: Fields) -> tuple[object, str]:
        """A cell's value and openpyxl's letter for its type."""
        if kind == _BLANK:
            return None, "n"
        if kind == _SHARED_TEXT:
            index = fields.uint32()
            if index >= len(self._strings):
                raise DamagedError(f"shared text {index} does not exist")
            return self._strings[index], "s"
        if kind in _ERRORS:
            code = fields.uint8()
            if code not in _ERROR_TEXTS:
                raise DamagedError(f"error value {code} does not exist")
            return _ERROR_TEXTS[code], "e"
        if kind in _BOOLEANS:
            return bool(fields.uint8()), "b"
        if kind == _RK or kind in _NUMBERS:
            return _number(_rk(fields.uint32()) if kind == _RK else fields.double()), "n"
        if kind == _RICH_TEXT:
            fields.skip(1)
        return fields.text(), "s"

    def _moment(self, value: object, elapsed: bool) -> tuple[object, str]:
        """A date, time or duration; an error, as openpyxl reads it, when none is that far off."""
        if value is None:
            return None, "n"
        try:
            return from_excel(value, self._book.epoch, timedelta=elapsed), "d"
        except (OverflowError, ValueError):
            return "#VALUE!", "e"


def _rk(packed: int) -> float:
    """An RkNumber: 30 bits of an integer or of a double, divided by 100 if the first bit is set."""
    if packed & 2:
        number = float((packed >> 2) - (packed >> 31 << 30))
    else:
        (number,) = struct.unpack("<d", struct.pack("<II", 0, packed & ~3))
    return number / 100 if packed & 1 else number


def _number(value: float) -> int | float:
    if not math.isfinite(value):
        raise DamagedError("a number is infinite or not a number")
    return int(value) if value.is_integer() and abs(value) < 1e15 else value
