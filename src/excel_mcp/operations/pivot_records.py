"""The pivot cache records, written straight to XML.

A big source has millions of records items; one openpyxl object per item takes minutes and
gigabytes, so the records are written as text instead.
"""

import datetime as dt
from collections.abc import Sequence
from collections.abc import Set as AbstractSet
from typing import IO

from openpyxl.compat import safe_string
from openpyxl.pivot.record import RecordList
from openpyxl.xml.constants import SHEET_MAIN_NS

from excel_mcp.calc.values import ExcelError
from excel_mcp.operations.pivot_source import Value

ESCAPES = str.maketrans(
    {
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "\n": "&#10;",
        "\r": "&#13;",
        "\t": "&#9;",
    }
)
BATCH_CHARACTERS = 1 << 20


class PivotRecords(RecordList):
    """Records stored column-by-column; ``shared`` marks columns holding shared-item indexes."""

    def __init__(
        self, columns: Sequence[Sequence[Value]], shared: AbstractSet[int] = frozenset()
    ) -> None:
        super().__init__()
        self.columns = columns
        self.shared = shared

    @property
    def count(self) -> int:
        return len(self.columns[0]) if self.columns else 0

    def _write(self, archive, manifest) -> None:
        with archive.open(self.path[1:], "w", force_zip64=True) as stream:
            _write_xml(stream, self.columns, self.shared)
        manifest.append(self)


def _write_xml(
    stream: IO[bytes], columns: Sequence[Sequence[Value]], shared: AbstractSet[int]
) -> None:
    count = len(columns[0]) if columns else 0
    is_shared = [index in shared for index in range(len(columns))]
    stream.write(f'<pivotCacheRecords xmlns="{SHEET_MAIN_NS}" count="{count}">'.encode())
    batch: list[str] = []
    size = 0
    for row_index in range(count):
        record = (
            "<r>"
            + "".join(
                f'<x v="{col[row_index]}" />' if flag else _item(col[row_index])
                for col, flag in zip(columns, is_shared, strict=True)
            )
            + "</r>"
        )
        batch.append(record)
        size += len(record)
        if size >= BATCH_CHARACTERS:
            stream.write("".join(batch).encode())
            batch, size = [], 0
    if batch:
        stream.write("".join(batch).encode())
    stream.write(b"</pivotCacheRecords>")


def _item(item: Value) -> str:
    match item:
        case None:
            return "<m />"
        case str():
            return f'<s v="{item.translate(ESCAPES)}" />'
        case bool():
            return f'<b v="{int(item)}" />'
        case ExcelError():
            return f'<e v="{item.code}" />'
        case dt.datetime():
            return f'<d v="{item.isoformat()}" />'
        case _:
            return f'<n v="{safe_string(item)}" />'
