"""openpyxl's Excel tokenizer, taught that ``'`` escapes a bracket in a column name and that
``#REF!`` can end a range."""

import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError

_BRACKET = re.compile(r"'.|[\[\]]", re.S)
_REF_ERROR = "#REF!"


class FormulaTokenizer(Tokenizer):
    """Reads ``Sales[x'[]``, the column "x[", which openpyxl takes for an open bracket, and
    ``INDEX(A1:A9,2):#REF!``, what is left when the cell at the end is deleted."""

    def _parse_error(self) -> int:
        ends_a_range = self.token == [":"] and self.items and self.items[-1].subtype == Token.CLOSE
        if not (ends_a_range and self.formula.startswith(_REF_ERROR, self.offset)):
            return super()._parse_error()  # pyright: ignore[reportAttributeAccessIssue]
        self.token.clear()
        self.items.append(Token(f":{_REF_ERROR}", Token.OPERAND, Token.ERROR))
        return len(_REF_ERROR)

    def _parse_brackets(self) -> int:
        depth = 0
        for match in _BRACKET.finditer(self.formula, self.offset):
            depth += {"[": 1, "]": -1}.get(match[0], 0)
            if depth == 0:
                self.token.append(self.formula[self.offset : match.end()])
                return match.end() - self.offset
        raise TokenizerError(f"Encountered unmatched '[' in {self.formula}")
