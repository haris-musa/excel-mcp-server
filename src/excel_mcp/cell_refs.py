"""The cells a reference in a formula names, as in ``Data!$A$1:B5``."""

import re
from dataclasses import dataclass

from openpyxl.utils.cell import column_index_from_string, get_column_letter

from excel_mcp.formula_tokens import split_top_level
from excel_mcp.refs import COLUMN, MAX_COLUMN, MAX_ROW, ROW, row_number

_END = re.compile(rf"(?:(\$?)({COLUMN}))?(?:(\$?)({ROW}))?")


@dataclass(frozen=True)
class ReferenceEnd:
    """One end of a reference: a cell, a whole column or a whole row, with its ``$`` markers."""

    column: int | None
    column_fixed: bool
    row: int | None
    row_fixed: bool

    def moved(self, rows: int, columns: int) -> "ReferenceEnd | None":
        """The end after copying its formula by some lines, or None if that leaves the sheet."""
        column = self.column if self.column is None or self.column_fixed else self.column + columns
        row = self.row if self.row is None or self.row_fixed else self.row + rows
        if (column is not None and not 1 <= column <= MAX_COLUMN) or (
            row is not None and not 1 <= row <= MAX_ROW
        ):
            return None
        return ReferenceEnd(column, self.column_fixed, row, self.row_fixed)

    def text(self) -> str:
        column = ""
        if self.column is not None:
            column = ("$" if self.column_fixed else "") + get_column_letter(self.column)
        row = "" if self.row is None else ("$" if self.row_fixed else "") + str(self.row)
        return column + row


def split_reference(text: str) -> tuple[str | None, list[ReferenceEnd]] | None:
    """The sheet qualifier and the cells of a plain reference; None for names and the like."""
    pieces = split_top_level(text, "!")
    if len(pieces) > 2:
        return None
    parts = [parse_end(part) for part in split_top_level(pieces[-1], ":")]
    cells = [part for part in parts if part is not None]
    if len(cells) != len(parts) or len(cells) > 2:
        return None
    if len(cells) == 1 and None in (cells[0].row, cells[0].column):
        return None  # A bare "Tax" is a name, not column Tax.
    return (pieces[0] if len(pieces) == 2 else None), cells


def parse_end(text: str) -> ReferenceEnd | None:
    """None for anything else, such as the name ``ZIP1``, which is past the last column."""
    match = _END.fullmatch(text)
    if not text or match is None:
        return None
    column_fixed, letters, row_fixed, digits = match.groups()
    return ReferenceEnd(
        column_index_from_string(letters.upper()) if letters else None,
        column_fixed == "$",
        row_number(digits) if digits else None,
        row_fixed == "$",
    )
