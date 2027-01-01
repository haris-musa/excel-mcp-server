"""Translating a shared formula to the cells that use it, tokenizing it once.

openpyxl translates a shared formula for each cell by taking its master apart again and
moving the references, so a long formula filled over many cells costs its length for every
cell. `SharedTranslator` takes the master apart once, into the text between its references and
the references' relative rows and columns, so a cell costs only its references and a join.
The result matches openpyxl's `Translator`, except that sheet-qualified defined names
(e.g. ``Sheet1!Name``) preserve their sheet qualifier instead of silently dropping it,
that every end of a range moves (`range_ends`), that names such as ``ZIP1`` stay, and that a
reference past an edge of the sheet goes on at the opposite edge, as Excel reads the file.
(A formula that is copied there gets #REF!: see `rewrite.Mover`.)
"""

from functools import lru_cache

import openpyxl.worksheet._reader as sheet_reader
from openpyxl.formula.tokenizer import Token
from openpyxl.formula.translate import Translator
from openpyxl.utils import coordinate_to_tuple, get_column_letter

from excel_mcp.cell_refs import split_reference
from excel_mcp.formula_tokens import FormulaTokenizer
from excel_mcp.range_ends import range_ends
from excel_mcp.refs import MAX_COLUMN, MAX_ROW

Moving = tuple[bool, int]
"""A relative column (True) or row (False) of a reference, as its number."""


class SharedTranslator(Translator):
    row: int
    col: int

    def __init__(self, formula: str, origin: str) -> None:
        self.row, self.col = coordinate_to_tuple(origin)
        self.tokenizer = FormulaTokenizer(formula)
        self._constant: str | None = None
        items: list[str | Moving] = []
        tokens = self.tokenizer.items
        if not tokens:
            self._constant = ""
        elif tokens[0].type == Token.LITERAL:
            self._constant = tokens[0].value
        else:
            items.append("=")
            for token in tokens:
                if token.type == Token.OPERAND and token.subtype == Token.RANGE:
                    self._split_ends(token.value, items)
                elif token.type == Token.FUNC and ":" in token.value:
                    head, colon, function = token.value.rpartition(":")
                    self._split_ends(head, items)
                    items.append(colon + function)
                else:
                    items.append(token.value)
        # The text before each moving part and after the last: one more than there are parts.
        self._texts: list[str] = []
        self._moving: list[Moving] = []
        run: list[str] = []
        for item in items:
            if isinstance(item, str):
                run.append(item)
            else:
                self._texts.append("".join(run))
                self._moving.append(item)
                run = []
        self._texts.append("".join(run))
        self._columns_at: int | None = None
        self._folded: tuple[list[str], list[int]] = ([], [])

    def _split_ends(self, reference: str, items: list[str | Moving]) -> None:
        for number, end in enumerate(range_ends(reference)):
            if number:
                items.append(":")
            self._split_range(end, items)

    def _split_range(self, reference: str, items: list[str | Moving]) -> None:
        split = split_reference(reference)
        if split is None:
            items.append(reference)
            return
        sheet, cells = split
        if sheet is not None:
            items.append(f"{sheet}!")
        for number, cell in enumerate(cells):
            if number:
                items.append(":")
            if cell.column is not None:
                fixed = f"${_letters(cell.column)}"
                items.append(fixed if cell.column_fixed else (True, cell.column))
            if cell.row is not None:
                items.append(f"${cell.row}" if cell.row_fixed else (False, cell.row))

    def translate_formula(
        self, dest: str | None = None, row_delta: int = 0, col_delta: int = 0
    ) -> str:
        if self._constant is not None:
            return self._constant
        if dest:
            row, column = coordinate_to_tuple(dest)
            row_delta, col_delta = row - self.row, column - self.col
        texts, rows = self._with_columns(col_delta)
        out = [texts[0]]
        for number, text in zip(rows, texts[1:], strict=True):
            out.append(str((number + row_delta - 1) % MAX_ROW + 1))
            out.append(text)
        return "".join(out)

    def _with_columns(self, delta: int) -> tuple[list[str], list[int]]:
        """The texts around the rows of the references, with the columns moved by ``delta``.
        A formula filled down moves them all by the same, so the last one is kept."""
        if self._columns_at != delta:
            texts: list[str] = []
            rows: list[int] = []
            run = [self._texts[0]]
            for (column, number), text in zip(self._moving, self._texts[1:], strict=True):
                if column:
                    run += (_letters(number + delta), text)
                else:
                    rows.append(number)
                    texts.append("".join(run))
                    run = [text]
            texts.append("".join(run))
            self._folded, self._columns_at = (texts, rows), delta
        return self._folded


@lru_cache(maxsize=4096)
def _letters(number: int) -> str:
    return get_column_letter((number - 1) % MAX_COLUMN + 1)


def install() -> None:
    """Make openpyxl translate the shared formulas of the sheets it reads with it. Safe to
    call again."""
    sheet_reader.Translator = SharedTranslator  # pyright: ignore[reportAttributeAccessIssue]
