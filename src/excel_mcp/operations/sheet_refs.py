"""Re-pointing references when a sheet is copied, as Excel does."""

from collections.abc import Container
from dataclasses import dataclass

from openpyxl.utils import quote_sheetname

from excel_mcp.formula_tokens import split_top_level
from excel_mcp.formulas import unquote
from excel_mcp.operations.tables import is_valid_name
from excel_mcp.rewrite import ReferenceRewriter, within_limit


@dataclass
class SheetCopyRefs(ReferenceRewriter):
    """References to the source sheet or its tables become references to the copy's."""

    source: str
    target: str
    tables: dict[str, str]
    """Lower-case source table name to the copy's table name."""
    sheets: Container[str] | None

    def formula(self, formula: str, host: str) -> str:
        if "!" not in formula and "[" not in formula:  # Nothing in it names a sheet or a table.
            return formula
        return super().formula(formula, host)

    def reference(self, text: str, host: str) -> str:
        parts = split_top_level(text, "!")
        if len(parts) > 1 and unquote(parts[0]).casefold() == self.source.casefold():
            return "!".join([quote_sheetname(self.target), *parts[1:]])
        table, bracket, rest = text.partition("[")
        if bracket and table.casefold() in self.tables:
            return self.tables[table.casefold()] + bracket + rest
        return text


@dataclass
class SheetRenameRefs(ReferenceRewriter):
    """References to a renamed sheet name the new one, quoted as it needs."""

    old: str
    new: str
    sheets: Container[str] | None

    def formula(self, formula: str, host: str) -> str:
        if "!" not in formula:  # Nothing in it names a sheet.
            return formula
        return within_limit(super().formula(formula, host), formula)

    def reference(self, text: str, host: str) -> str:
        pieces = split_top_level(text, "!")
        if len(pieces) < 2:
            return text
        names = unquote(pieces[0]).split(":")
        if self.old.casefold() not in (name.casefold() for name in names):
            return text
        renamed = [self.new if name.casefold() == self.old.casefold() else name for name in names]
        return f"{_qualifier(':'.join(renamed))}!{'!'.join(pieces[1:])}"


def _qualifier(names: str) -> str:
    """The sheet part of a reference: quoted only when Excel would quote it."""
    if is_valid_name(names.replace(":", "_")):
        return names
    return "'" + names.replace("'", "''") + "'"
