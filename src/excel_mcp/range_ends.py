"""The references that ":" joins in one token of a formula, such as ``Data!A2:Data!A10``."""

import re
from collections.abc import Container

from excel_mcp.cell_refs import parse_end
from excel_mcp.formula_tokens import split_top_level
from excel_mcp.refs import COLUMN, ROW

_SHEET = re.compile(r"[\w.]+")
# Most ranges, recognized at once: a large sheet has hundreds of thousands.
_CELL = rf"\$?{COLUMN}\$?{ROW}"
_PLAIN_RANGE = re.compile(rf"(?:(?:[\w.]+|'[^':!]+')!)?{_CELL}:{_CELL}")


def range_ends(token: str, sheets: Container[str] | None = None) -> list[str]:
    """Split a token at each ":" that is an operator: Excel moves what it joins one by one.

    ``Data!A2:A10`` and ``Jan:Mar!A1`` are one reference each, ``Data!A2:Data!A10``,
    ``ZIP1:A10`` and ``A1:B2:C3`` (``A1:B2`` and ``C3``) are two. ``:A10``, which follows a
    function, is an empty text and ``A10``.

    ``Start:Data!A1`` starts at a name unless Start is a sheet. ``sheets`` holds the names of
    the sheets in lower case; without it, this is taken for one reference on several sheets.
    """
    if ":" not in token or _PLAIN_RANGE.fullmatch(token):
        return [token]
    ends: list[str] = []
    for part in split_top_level(token, ":"):
        if ends and _is_one_reference(ends[-1], part, sheets):
            ends[-1] += f":{part}"
        else:
            ends.append(part)
    return ends


def _is_one_reference(first: str, part: str, sheets: Container[str] | None) -> bool:
    if part.startswith("#"):  # A deleted end.
        return False
    *sheet, cells = split_top_level(first, "!")
    start = parse_end(cells)
    if len(split_top_level(part, "!")) == 1:
        end = parse_end(part)
        return (
            start is not None
            and end is not None
            and (start.column is None) == (end.column is None)
            and (start.row is None) == (end.row is None)
        )
    if sheet or _SHEET.fullmatch(cells) is None:
        return False
    if start is not None and start.column and start.row:
        return False
    return sheets is None or cells.casefold() in sheets
