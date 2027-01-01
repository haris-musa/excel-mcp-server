"""A sheet's XML, split into the sheet without its rows and the rows, each with its place."""

import re
from array import array
from bisect import bisect_left, bisect_right
from collections.abc import Iterator, Sequence
from dataclasses import dataclass, field
from functools import cached_property
from itertools import pairwise
from typing import Any, Literal, overload
from zipfile import ZipFile, ZipInfo

from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.xml.constants import SHEET_MAIN_NS

from excel_mcp import lazy_shared
from excel_mcp.refs import MAX_ROW, CellRange, parse_range

SheetBytes = bytes | bytearray

_SHEET_DATA = b"<sheetData"
_SHEET_DATA_END = b"</sheetData>"
_ROW = re.compile(rb"<row\b[^<>]*>")
_ROW_WITH_NUMBER = re.compile(rb'<row\b[^<>]*?\br="(\d+)"[^<>]*>')
_ROW_NUMBER = re.compile(rb'\br="(\d+)"')
_HIDDEN = re.compile(rb'\bhidden="(?:1|true)"')
_CELL = re.compile(rb"<c[ >/]")
_CELL_COLUMN = re.compile(rb'<c\b[^<>]*?\br="([A-Z]+)\d')
_UNADDRESSED = re.compile(rb"<row\b(?![^<>]*\br=)|<c\b(?![^<>]*\br=)")
_TAG = re.compile(rb"<(row|c)\b([^<>]*)>")
_CELL_LETTERS = re.compile(rb'\br="([A-Z]+)\d')
# A row with attributes of its own (a height, a style, hidden), not just its number.
_ATTRIBUTED_ROW = re.compile(rb"<row\b[^>]*\s(?!r=|spans=|[\w.-]+:)[\w.-]+=[^>]*>")
# Markup that is read right only by an XML parser: elements with a namespace prefix, and
# formulas that hold a comment, a CDATA section or an escaped attribute.
_NEEDS_PARSER = re.compile(rb"<[^\s<>/:]++:(?:row|c|f)[\s/>]|<f\b[^<>&]*+(?:&|>[^<]*+<!)")
# An array formula over several cells that is not followed by a result.
_UNCALCULATED_ARRAY = re.compile(
    rb'<f\b(?=[^<>]*\bt="array")[^<>]*\bref="(\w+:\w+)"[^<>]*>[^<]*</f>(?!\s*<v\b[^>/]*>[^<])'
)
_ROOT = re.compile(rb'<worksheet\b[^<>]*?\bxmlns="([^"]+)"[^<>]*>')
_SCAN_CHUNK = 1 << 20
_READ_CHUNK = 1 << 18
_LARGE_PART = 1 << 20


def read_zip_member(
    archive: ZipFile,
    name: str | ZipInfo,
    mode: Literal["r", "w"] = "r",
    pwd: bytes | None = None,
    **options: Any,
) -> SheetBytes:
    """Read a zip entry without zlib's 2x growth spike on large members."""
    info = name if isinstance(name, ZipInfo) else archive.getinfo(name)
    size = info.file_size
    if size < _LARGE_PART:
        with ZipFile.open(archive, info, mode, pwd, **options) as part:
            return part.read()
    buf = bytearray(size)
    view = memoryview(buf)
    pos = 0
    with ZipFile.open(archive, info, mode, pwd, **options) as part:
        stream: Any = part
        while pos < size:
            got = stream.readinto(view[pos : pos + _READ_CHUNK])
            if not got:
                break
            pos += got
        rest = part.read()
    view.release()
    if rest or pos != size:
        del buf[pos:]
        buf.extend(rest)
    return buf


def uncalculated_arrays(data: SheetBytes) -> list[CellRange]:
    """The ranges of the legacy array formulas in a sheet's XML that have no stored results."""
    if b't="array"' not in data:
        return []
    return [parse_range(ref.decode()) for ref in _UNCALCULATED_ARRAY.findall(data)]


class _Spans(Sequence[tuple[int, int]]):
    """Lightweight view of contiguous ``(start, end)`` byte spans backed by an offset array."""

    __slots__ = ("_offsets",)

    def __init__(self, offsets: "array[int]") -> None:
        self._offsets = offsets

    def __len__(self) -> int:
        return max(0, len(self._offsets) - 1)

    def __iter__(self) -> Iterator[tuple[int, int]]:
        return pairwise(self._offsets)

    @overload
    def __getitem__(self, index: int) -> tuple[int, int]: ...

    @overload
    def __getitem__(self, index: slice) -> list[tuple[int, int]]: ...

    def __getitem__(self, index: int | slice) -> tuple[int, int] | list[tuple[int, int]]:
        offsets = self._offsets
        if isinstance(index, slice):
            return [(offsets[i], offsets[i + 1]) for i in range(*index.indices(len(self)))]
        if index < 0:
            index += len(self)
        if not 0 <= index < len(self):
            raise IndexError(index)
        return offsets[index], offsets[index + 1]


def offset_array(limit: int) -> "array[int]":
    """Unsigned integer array wide enough for offsets up to ``limit``."""
    return array("I" if limit < 2**32 else "Q")


@dataclass
class SheetSource:
    """A sheet's XML and where each of its rows is in it."""

    data: SheetBytes
    root: bytes
    row_numbers: "array[int]"
    offsets: "array[int]"
    hidden_rows: list[int]
    masters: dict[str, lazy_shared.SharedMaster] = field(default_factory=dict)
    attributed_rows: list[bytes] = field(default_factory=list)

    @property
    def spans(self) -> Sequence[tuple[int, int]]:
        return _Spans(self.offsets)

    def between(self, first: int, last: int) -> slice:
        """Where the rows numbered ``first`` to ``last`` are among the sheet's rows."""
        return slice(bisect_left(self.row_numbers, first), bisect_right(self.row_numbers, last))

    @cached_property
    def min_row(self) -> int:
        for number, (start, end) in zip(self.row_numbers, self.spans, strict=True):
            if _CELL.search(self.data, start, end):
                return number
        return 1

    @cached_property
    def max_row(self) -> int:
        for number, (start, end) in zip(
            reversed(self.row_numbers), reversed(self.spans), strict=True
        ):
            if _CELL.search(self.data, start, end):
                return number
        return 1

    @cached_property
    def columns(self) -> tuple[int, int]:
        """The first and last column that hold a cell."""
        indexes = {column_index_from_string(letters.decode()) for letters in self._letters}
        return (min(indexes), max(indexes)) if indexes else (1, 1)

    @property
    def max_column(self) -> int:
        return self.columns[1]

    @cached_property
    def _letters(self) -> set[bytes]:
        found: set[bytes] = set()
        offsets = self.offsets
        count = len(self.row_numbers)
        i = 0
        while i < count:
            start = offsets[i]
            j = bisect_right(offsets, start + _SCAN_CHUNK, i + 1, count)
            found.update(_CELL_COLUMN.findall(self.data, start, offsets[j]))
            i = j
        return found

    @cached_property
    def has_cells(self) -> bool:
        return any(_CELL.search(self.data, start, end) for start, end in self.spans)


def split_sheet(data: SheetBytes) -> tuple[bytes, SheetSource] | None:
    """The sheet without its rows, and the rows; None for a layout this does not handle.

    Rows and cells without a number or address are given one first, as their position
    says. The masters of shared formulas are indexed, as a row's formula can depend on the
    row that declares it.
    """
    root = _ROOT.search(data)
    start = data.find(_SHEET_DATA)
    end = data.find(_SHEET_DATA_END)
    if root is None or root[1] != SHEET_MAIN_NS.encode() or start < 0 or end < start:
        return None
    if _NEEDS_PARSER.search(data, start, end):
        return None
    if not _all_addressed(data, start, end) and _UNADDRESSED.search(data, start, end):
        data = bytes(data[:start]) + _address(data[start:end]) + bytes(data[end:])
        end = data.find(_SHEET_DATA_END)
    numbers = array("I")
    offsets = offset_array(len(data))
    hidden: list[int] = []
    attributed: list[bytes] = []
    has_hidden = b"hidden=" in data
    prev = -1
    for tag in _ROW_WITH_NUMBER.finditer(data, start, end):
        number = int(tag[1])
        if not prev < number <= MAX_ROW:
            return None
        prev = number
        numbers.append(number)
        offsets.append(tag.start())
        raw = tag[0]
        if raw.count(b"=") > 1:
            if has_hidden and _HIDDEN.search(raw):
                hidden.append(number)
            if _ATTRIBUTED_ROW.match(raw):
                attributed.append(raw)
    if numbers:
        offsets.append(end)
    without_rows = (
        bytes(data[:start]) + _SHEET_DATA + b"/>" + bytes(data[end + len(_SHEET_DATA_END) :])
    )
    masters = lazy_shared.index(data, start, end) if b't="shared"' in data else {}
    return without_rows, SheetSource(
        data, root.group(), numbers, offsets, hidden, masters, attributed
    )


def _all_addressed(data: SheetBytes, start: int, end: int) -> bool:
    """Whether every row and cell opens with its address, as counting them (quickly) shows."""
    return all(
        data.count(tag, start, end) == data.count(tag + b' r="', start, end)
        for tag in (b"<row", b"<c")
    )


def _address(rows: SheetBytes) -> bytearray:
    """The rows with the number of each row and the address of each cell that has none.

    Excel and openpyxl number them by position: a row after the one before it, a cell after
    the one before it in its row. Writers leave the numbers out to make the file smaller.
    """
    row = column = 0

    def addressed(tag: re.Match[bytes]) -> bytes:
        nonlocal row, column
        attributes = tag[2]
        if tag[1] == b"row":
            given = _ROW_NUMBER.search(attributes)
            row = int(given[1]) if given else row + 1
            column = 0
            return tag[0] if given else b'<row r="%d"%b>' % (row, attributes)
        given = _CELL_LETTERS.search(attributes)
        column = column_index_from_string(given[1].decode()) if given else column + 1
        if given:
            return tag[0]
        return b'<c r="%b%d"%b>' % (get_column_letter(column).encode(), row, attributes)

    bounds = [0, *(tag.start() for tag in _ROW.finditer(rows)), len(rows)]
    out = bytearray()
    for a, b in pairwise(bounds):
        out.extend(_TAG.sub(addressed, rows[a:b]))
    return out
