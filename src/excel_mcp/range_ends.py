"""The references that ":" joins in one token of a formula, such as ``Data!A2:Data!A10``."""

import re

from excel_mcp.formula_tokens import split_top_level

_END = re.compile(r"(\$?[A-Za-z]{1,3})?(\$?[0-9]+)?")
_SHEET = re.compile(r"[\w.]+")
# Most ranges, recognized at once: a large sheet has hundreds of thousands.
_CELL = r"\$?[A-Za-z]{1,3}\$?[0-9]+"
_PLAIN_RANGE = re.compile(rf"(?:(?:[\w.]+|'[^':!]+')!)?{_CELL}:{_CELL}")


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
    if part.startswith("#"):  # A deleted end.
        return False
    *sheet, cells = split_top_level(first, "!")
    start = _END.fullmatch(cells)
    if len(split_top_level(part, "!")) == 1:
        end = _END.fullmatch(part)
        return (
            start is not None
            and end is not None
            and [bool(text) for text in start.groups()] == [bool(text) for text in end.groups()]
        )
    # Jan:Mar!A1 on two sheets, which cannot be told from a name as in Start:Data!A1.
    is_cell = start is not None and all(start.groups())
    return not sheet and not is_cell and _SHEET.fullmatch(cells) is not None
