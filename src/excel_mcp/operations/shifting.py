"""Moving references when rows or columns are inserted or deleted, as Excel does."""

import re
from collections.abc import Container
from dataclasses import replace

from excel_mcp import plain_refs
from excel_mcp.cell_refs import ReferenceEnd, split_reference
from excel_mcp.formulas import unquote
from excel_mcp.package.lines import LineEdit
from excel_mcp.rewrite import REF_ERROR, ReferenceRewriter

_COLUMN_NAME = re.compile(r"\[([^\[\]#@][^\[\]]*)\]")


class Shifter(ReferenceRewriter):
    """Rewrites references for one edit. Like Excel, it leaves 3D references alone.

    ``dead_tables`` maps a lower-case table name to the lower-case names of its deleted
    columns, or to None when the whole table is deleted: references to them become #REF!.
    """

    def __init__(
        self,
        edit: LineEdit,
        dead_tables: dict[str, frozenset[str] | None],
        sheets: Container[str],
    ) -> None:
        self.edit = edit
        self.sheets = sheets
        self.dead_tables = dead_tables

    def formula(self, formula: str, host: str) -> str:
        if host.casefold() != self.edit.sheet.casefold():
            # Without a sheet name or a table, a reference is to the formula's own sheet.
            if "!" not in formula and "[" not in formula:
                return formula
        else:
            plain = plain_refs.sub(formula, self._plain)
            if plain is not None:
                return plain
        return super().formula(formula, host)

    def _plain(self, match: plain_refs.Match) -> str:
        """`reference` for a plain reference of a formula on the edited sheet."""
        ends = plain_refs.references(match)
        first, last = ends[0], ends[-1]
        rows = self.edit.axis == "rows"
        a, b = (first.row, last.row) if rows else (first.column, last.column)
        if a > b:
            first, last, a, b = last, first, b, a
        moved = self.edit.span(a, b)
        if moved is None:
            return REF_ERROR
        if len(ends) == 1:
            setattr(first, "row" if rows else "column", moved[0])
            return first.text()
        setattr(first, "row" if rows else "column", moved[0])
        setattr(last, "row" if rows else "column", moved[1])
        return f"{first.text()}:{last.text()}"

    def reference(self, text: str, host: str) -> str:
        table, bracket, _ = text.partition("[")
        if bracket and table.casefold() in self.dead_tables:
            dead = self.dead_tables[table.casefold()]
            columns = {name.casefold() for name in _COLUMN_NAME.findall(text)}
            return REF_ERROR if dead is None or columns & dead else text
        target = self.target(text, host)
        if target is None:
            return text
        prefix, parts = target
        moved = self._move(parts[0], parts[-1])
        if moved is None:
            return prefix + REF_ERROR
        return prefix + ":".join(part.text() for part in moved[: len(parts)])

    def target(self, text: str, host: str) -> tuple[str, list[ReferenceEnd]] | None:
        """The ``Sheet!`` prefix and the cells of a reference to the edited sheet."""
        split = split_reference(text)
        if split is None:
            return None
        qualifier, cells = split
        if (
            host if qualifier is None else unquote(qualifier)
        ).casefold() != self.edit.sheet.casefold():
            return None
        return ("" if qualifier is None else f"{qualifier}!"), cells

    def position(self, part: ReferenceEnd) -> tuple[int | None, bool]:
        """The row or column an end of a reference sits in, and whether it is fixed with $."""
        if self.edit.axis == "rows":
            return part.row, part.row_fixed
        return part.column, part.column_fixed

    def _move(
        self, first: ReferenceEnd, last: ReferenceEnd
    ) -> tuple[ReferenceEnd, ReferenceEnd] | None:
        rows = self.edit.axis == "rows"
        a, b = (first.row, last.row) if rows else (first.column, last.column)
        if a is None or b is None:
            return first, last
        if a > b:
            first, last, a, b = last, first, b, a
        moved = self.edit.span(a, b)
        if moved is None:
            return None
        if rows:
            return replace(first, row=moved[0]), replace(last, row=moved[1])
        return replace(first, column=moved[0]), replace(last, column=moved[1])


class _Reanchor(ReferenceRewriter):
    """Undo a row-insertion shift on relative row references at or below the moved first row."""

    def __init__(self, edit: LineEdit, sheets: Container[str]) -> None:
        self.edit = edit
        self.sheets = sheets

    def reference(self, text: str, host: str) -> str:
        split = split_reference(text)
        if split is None:
            return text
        qualifier, cells = split
        if (
            host if qualifier is None else unquote(qualifier)
        ).casefold() != self.edit.sheet.casefold():
            return text
        threshold = self.edit.at + self.edit.count
        moved = [
            replace(part, row=part.row - self.edit.count)
            if part.row is not None and not part.row_fixed and part.row >= threshold
            else part
            for part in cells
        ]
        prefix = "" if qualifier is None else f"{qualifier}!"
        return prefix + ":".join(part.text() for part in moved)


def reanchor_inserted_rows(formula: str, host: str, edit: LineEdit, sheets: Container[str]) -> str:
    """Re-anchor a table calculatedColumnFormula after inserting rows at its first data row."""
    return _Reanchor(edit, sheets).operand(formula, host)
