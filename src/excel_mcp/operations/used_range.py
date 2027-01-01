"""The used range of a sheet, found in its XML text without parsing the cells.

Parsing every cell of a big sheet takes seconds; the text of the file holds the answer in a
form a regular expression finds at the speed of a copy. Only sheets laid out the way Excel and
openpyxl write them are read this way: every row and cell starts with its own reference
(``<row r="5"``, ``<c r="B5"``) and rows are in order. For any other layout the caller
parses the cells, which gives the same result.
"""

import re
from bisect import bisect_right
from typing import cast

from openpyxl.utils import column_index_from_string

from excel_mcp.lazy_source import SheetBytes, offset_array, uncalculated_arrays
from excel_mcp.refs import MAX_ROW, CellRange

_ROW = re.compile(rb'<row r="(\d+)"')
# A cell that holds a value or a formula: its first child has content ("<v></v>" has none).
_VALUE = re.compile(rb'<c r="([A-Z]+)\d+"[^>/]*>\s*(?:<f[\s>/]|<v>[^<]|<is[\s>/])')
_EMPTY_DATA = re.compile(rb"<sheetData\s*/>")
_EMPTY = CellRange(1, 1, 1, 1)
_SCAN_CHUNK = 1 << 20


def used_range_in(xml: SheetBytes) -> CellRange | None:
    """The smallest range holding every cell with a value, also one that an array formula will
    give it, or None for an unusual layout."""
    if _EMPTY_DATA.search(xml):
        return _EMPTY
    start, end = xml.find(b"<sheetData"), xml.find(b"</sheetData>")
    if start < 0 or end < start:
        return None
    offsets = offset_array(end)
    previous = -1
    for match in _ROW.finditer(xml, start, end):
        number = int(match[1])
        if not previous < number <= MAX_ROW:
            return None
        previous = number
        offsets.append(match.start())
    count = len(offsets)
    if xml.count(b"<row", start, end) != count or xml.count(b"<c ", start, end) + xml.count(
        b"<c>", start, end
    ) != xml.count(b'<c r="', start, end):
        return None
    offsets.append(end)
    filled = (i for i in range(count) if _VALUE.search(xml, offsets[i], offsets[i + 1]))
    first = next(filled, None)
    if first is None:
        return _EMPTY
    last = next(
        i for i in range(count - 1, -1, -1) if _VALUE.search(xml, offsets[i], offsets[i + 1])
    )
    letters: set[bytes] = set()
    i = 0
    while i < count:
        pos = offsets[i]
        j = bisect_right(offsets, pos + _SCAN_CHUNK, i + 1, count)
        letters.update(_VALUE.findall(xml, pos, offsets[j]))
        i = j
    columns = {column_index_from_string(name.decode()) for name in letters}
    arrays = uncalculated_arrays(xml)
    return CellRange(
        _row_number(xml, offsets[first]),
        min(columns),
        max([_row_number(xml, offsets[last]), *(array.max_row for array in arrays)]),
        max([*columns, *(array.max_col for array in arrays)]),
    )


def _row_number(xml: SheetBytes, start: int) -> int:
    tag = cast(re.Match[bytes], _ROW.match(xml, start))
    return int(tag[1])
