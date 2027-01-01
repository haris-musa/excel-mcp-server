"""The references that ":" joins in one token of a formula, such as ``Data!A2:Data!A10``."""

import re

from openpyxl.utils import column_index_from_string

from excel_mcp.formula_tokens import split_top_level
from excel_mcp.refs import MAX_COLUMN, MAX_ROW, row_number

_END = re.compile(r"(\$?[A-Za-z]{1,3})?(\$?[0-9]+)?")
_SHEET = re.compile(r"[\w.]+")
# Most ranges, recognized at once: a large sheet has hundreds of thousands. Columns of up to two
# letters and rows of up to six digits are always on the sheet.
_CELL = r"\$?[A-Za-z]{1,2}\$?[0-9]{1,6}"
_PLAIN_RANGE = re.compile(rf"(?:(?:[\w.]+|'[^':!]+')!)?{_CELL}:{_CELL}")


def column_and_row(text: str) -> tuple[str, str] | None:
    """``$A`` and ``10`` of the cell ``$A10``, with one of them empty for a column or a row;
    None for a name such as ``ZIP1``, which is past the last column."""
    match = _END.fullmatch(text)
    if match is None or not text:
        return None
    column, row = match[1] or "", match[2] or ""
    letters = column.lstrip("$")
    if len(letters) == 3 and column_index_from_string(letters.upper()) > MAX_COLUMN:
        return None
    if row and not 1 <= row_number(row.lstrip("$")) <= MAX_ROW:
        return None
    return column, row


def range_ends(token: str) -> list[str]:
    """Split a token at each ":" that is an operator: Excel moves what it joins one by one.

    ``Data!A2:A10`` and ``Jan:Mar!A1`` are one reference each, ``Data!A2:Data!A10``,
    ``Start:A10`` and ``A1:B2:C3`` (``A1:B2`` and ``C3``) are two. ``:A10``, which follows a
    function, is an empty text and ``A10``.
    """
    if ":" not in token or _PLAIN_RANGE.fullmatch(token):
        return [token]
    ends: list[str] = []
    for part in split_top_level(token, ":"):
        if ends and _is_one_reference(ends[-1], part):
            ends[-1] += f":{part}"
        else:
            ends.append(part)
    return ends


def _is_one_reference(first: str, part: str) -> bool:
    *sheet, cells = split_top_level(first, "!")
    start = column_and_row(cells)
    if len(split_top_level(part, "!")) == 1:
        end = column_and_row(part)
        return (
            start is not None
            and end is not None
            and [bool(text) for text in start] == [bool(text) for text in end]
        )
    # Jan:Mar!A1 on two sheets, which cannot be told from a name as in Start:Data!A1.
    is_cell = start is not None and all(start)
    return not sheet and not is_cell and _SHEET.fullmatch(cells) is not None
