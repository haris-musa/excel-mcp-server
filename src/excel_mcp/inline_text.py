"""Keep literal inline text when reading a workbook with rich text enabled.

openpyxl's rich-text reader removes every 'x005F_' as it does for shared strings. Its
ordinary inline reader and writer treat that sequence literally, so an edit would lose
characters even from plain text. Only change the inline reader during our own loads.
"""

from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from typing import Any

import openpyxl.worksheet._reader as sheet_reader
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import Text

_reading = ContextVar("reading_inline_text", default=False)
_parse = sheet_reader.parse_richtext_string


@contextmanager
def preserve() -> Iterator[None]:
    token = _reading.set(True)
    try:
        yield
    finally:
        _reading.reset(token)


def _inline(element: Any) -> str | CellRichText:
    if not _reading.get() or not any("x005F_" in part for part in element.itertext()):
        return _parse(element)
    text = Text.from_tree(element)
    assert text is not None
    if not text.r:
        return text.t or ""
    return CellRichText([TextBlock(r.rPr, r.t or "") if r.rPr else r.t or "" for r in text.r])


def install() -> None:
    sheet_reader.parse_richtext_string = _inline
