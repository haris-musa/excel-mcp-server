"""openpyxl's Excel tokenizer, taught that ``'`` escapes a bracket in a column name."""

import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError

_BRACKET = re.compile(r"'.|[\[\]]", re.S)


class FormulaTokenizer(Tokenizer):
    """Reads ``Sales[x'[]``, the column "x[", which openpyxl takes for an open bracket."""

    def _parse_brackets(self) -> int:
        depth = 0
        for match in _BRACKET.finditer(self.formula, self.offset):
            depth += {"[": 1, "]": -1}.get(match[0], 0)
            if depth == 0:
                self.token.append(self.formula[self.offset : match.end()])
                return match.end() - self.offset
        raise TokenizerError(f"Encountered unmatched '[' in {self.formula}")
