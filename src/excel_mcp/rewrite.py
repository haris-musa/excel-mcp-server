"""Rewriting the references inside formulas, shared by sheet copies and row or column edits.

Formulas are tokenized with openpyxl's Excel tokenizer and only the reference
tokens are rewritten, so text, names and functions are never touched.
"""

from abc import ABC, abstractmethod
from collections.abc import Container, Iterable, Iterator
from typing import Any

from openpyxl.chart.data_source import MultiLevelStrRef, NumRef, StrRef
from openpyxl.descriptors.serialisable import Serialisable
from openpyxl.formula.tokenizer import Token

from excel_mcp.calc.parser import MAX_FORMULA_LENGTH
from excel_mcp.cell_refs import split_reference
from excel_mcp.errors import LimitExceededError
from excel_mcp.formula_tokens import FormulaTokenizer
from excel_mcp.range_ends import range_ends

REF_ERROR = "#REF!"


def within_limit(rewritten: str, formula: str) -> str:
    """The rewritten formula, refused if that made it longer than Excel allows."""
    if len(rewritten) > max(MAX_FORMULA_LENGTH, len(formula)):
        raise LimitExceededError(
            f"A formula would be longer than {MAX_FORMULA_LENGTH:,} characters, the limit in "
            "Excel, with its references written out. Use shorter names, or split the formula."
        )
    return rewritten


class ReferenceRewriter(ABC):
    """Rewrites each reference of a formula; ``host`` is the sheet the formula is written on."""

    sheets: Container[str] | None = None
    """The workbook's `folded` sheet names, for a rewriter that changes some sheets only: they
    tell whether ``Start:Data!A1`` starts at a name or on a sheet."""

    @abstractmethod
    def reference(self, text: str, host: str) -> str:
        """Rewrite one reference such as ``Sheet1!$A$1:B5``; names stay as they are."""

    def formula(self, formula: str, host: str) -> str:
        """Rewrite a formula that starts with "=" ."""
        tokenizer = FormulaTokenizer(formula)
        for token in tokenizer.items:
            if token.subtype == Token.RANGE:
                token.value = self._ends(token.value, host)
            elif token.type == Token.FUNC and token.subtype == Token.OPEN and ":" in token.value:
                # A reference can start a range that ends in a function, as in "A1:INDEX(".
                head, colon, function = token.value.rpartition(":")
                token.value = self._ends(head, host) + colon + function
        return tokenizer.render()

    def _ends(self, text: str, host: str) -> str:
        return ":".join(self.reference(end, host) for end in range_ends(text, self.sheets))

    def operand(self, operand: str, host: str) -> str:
        """`formula` for text stored without the "=", as in names, rules and chart references."""
        return self.formula(f"={operand}", host).removeprefix("=")


class Mover(ReferenceRewriter):
    """Rewrites a formula as Excel does when it is copied: only relative references move, and
    one that leaves the sheet becomes #REF!."""

    def __init__(self, rows: int, columns: int) -> None:
        self.rows = rows
        self.columns = columns

    def reference(self, text: str, host: str) -> str:
        split = split_reference(text)
        if split is None:
            return text
        qualifier, cells = split
        moved = [cell.moved(self.rows, self.columns) for cell in cells]
        prefix = "" if qualifier is None else f"{qualifier}!"
        if None in moved:
            return prefix + REF_ERROR
        return prefix + ":".join(cell.text() for cell in moved if cell)


def folded(sheet_names: Iterable[str]) -> frozenset[str]:
    """Sheet names in lower case, as Excel compares them."""
    return frozenset(name.casefold() for name in sheet_names)


def chart_references(node: Any) -> Iterator[NumRef | StrRef | MultiLevelStrRef]:
    """Every cell reference inside a chart: series values, categories, titles."""
    if isinstance(node, NumRef | StrRef | MultiLevelStrRef):
        yield node
    elif isinstance(node, Serialisable):
        for field, value in vars(node).items():
            if field != "_charts":
                yield from chart_references(value)
    elif isinstance(node, list | tuple):
        for item in node:
            yield from chart_references(item)
