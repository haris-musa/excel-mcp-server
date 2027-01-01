"""openpyxl's Excel tokenizer, taught that ``'`` escapes a bracket in a column name and that
``#REF!`` can end a range."""

import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError

_BRACKET = re.compile(r"'.|[\[\]]", re.S)
_REF_ERROR = "#REF!"


class FormulaTokenizer(Tokenizer):
    """Reads ``Sales[x'[]``, the column "x[", which openpyxl takes for an open bracket, and
    ``A2:#REF!``, what is left when the cell at the end of a range is deleted."""

    def _parse_error(self) -> int:
        ends_a_range = self.token and self.token[-1] == ":"
        if not (ends_a_range and self.formula.startswith(_REF_ERROR, self.offset)):
            return super()._parse_error()  # pyright: ignore[reportAttributeAccessIssue]
        self.token.append(_REF_ERROR)
        return len(_REF_ERROR)

    def _parse_brackets(self) -> int:
        depth = 0
        for match in _BRACKET.finditer(self.formula, self.offset):
            depth += {"[": 1, "]": -1}.get(match[0], 0)
            if depth == 0:
                self.token.append(self.formula[self.offset : match.end()])
                return match.end() - self.offset
        raise TokenizerError(f"Encountered unmatched '[' in {self.formula}")


def split_top_level(text: str, separator: str) -> list[str]:
    """Split at ``separator`` outside quoted sheet names and outside brackets.

    Brackets hold table columns ("Table1[[Col1]:[Col2]]") or a workbook ("[1]"),
    and inside them "'" escapes the next character.
    """
    parts = []
    start = depth = 0
    quoted = escaped = False
    for index, character in enumerate(text):
        if escaped:
            escaped = False
        elif quoted:
            quoted = character != "'"
        elif depth:
            escaped = character == "'"
            depth += {"[": 1, "]": -1}.get(character, 0)
        elif character == "'":
            quoted = True
        elif character == "[":
            depth = 1
        elif character == separator:
            parts.append(text[start:index])
            start = index + 1
    parts.append(text[start:])
    return parts
