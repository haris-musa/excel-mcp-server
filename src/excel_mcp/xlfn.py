"""Storage names of functions added after Excel 2007.

Excel stores these with a prefix (``_xlfn.IFS``). A formula written without it is
reported as #NAME? when the file is opened, and some (``SORT``) stop the file from
opening at all, so formulas are prefixed when they are written. The names that LET
declares, and the parameters of LAMBDA, are stored with a ``_xlpm.`` prefix.
"""

import re
from dataclasses import dataclass, field

from openpyxl.formula.tokenizer import Token, TokenizerError
from openpyxl.utils import column_index_from_string

from excel_mcp.formula_syntax import KNOWN_FUNCTIONS
from excel_mcp.formula_tokens import FormulaTokenizer, split_top_level
from excel_mcp.refs import MAX_COLUMN
from excel_mcp.spill import show_spills

_XLFN = [
    "ACOT",
    "ACOTH",
    "AGGREGATE",
    "ARABIC",
    "ARRAYTOTEXT",
    "BASE",
    "BETA.DIST",
    "BETA.INV",
    "BINOM.DIST",
    "BINOM.DIST.RANGE",
    "BINOM.INV",
    "BITAND",
    "BITLSHIFT",
    "BITOR",
    "BITRSHIFT",
    "BITXOR",
    "BYCOL",
    "BYROW",
    "CEILING.MATH",
    "CEILING.PRECISE",
    "CHISQ.DIST",
    "CHISQ.DIST.RT",
    "CHISQ.INV",
    "CHISQ.INV.RT",
    "CHISQ.TEST",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "COMBINA",
    "CONCAT",
    "CONFIDENCE.NORM",
    "CONFIDENCE.T",
    "COT",
    "COTH",
    "COVARIANCE.P",
    "COVARIANCE.S",
    "CSC",
    "CSCH",
    "DAYS",
    "DECIMAL",
    "DROP",
    "ENCODEURL",
    "ERF.PRECISE",
    "ERFC.PRECISE",
    "EXPAND",
    "EXPON.DIST",
    "F.DIST",
    "F.DIST.RT",
    "F.INV",
    "F.INV.RT",
    "F.TEST",
    "FIELDVALUE",
    "FILTERXML",
    "FLOOR.MATH",
    "FLOOR.PRECISE",
    "FORECAST.ETS",
    "FORECAST.ETS.CONFINT",
    "FORECAST.ETS.SEASONALITY",
    "FORECAST.ETS.STAT",
    "FORECAST.LINEAR",
    "FORMULATEXT",
    "GAMMA",
    "GAMMA.DIST",
    "GAMMA.INV",
    "GAMMALN.PRECISE",
    "GAUSS",
    "GROUPBY",
    "HSTACK",
    "HYPGEOM.DIST",
    "IFNA",
    "IFS",
    "IMAGE",
    "IMCOSH",
    "IMCOT",
    "IMCSC",
    "IMCSCH",
    "IMSEC",
    "IMSECH",
    "IMSINH",
    "IMTAN",
    "ISFORMULA",
    "ISOMITTED",
    "ISOWEEKNUM",
    "LAMBDA",
    "LET",
    "LOGNORM.DIST",
    "LOGNORM.INV",
    "MAKEARRAY",
    "MAP",
    "MAXIFS",
    "MINIFS",
    "MODE.MULT",
    "MODE.SNGL",
    "MUNIT",
    "NEGBINOM.DIST",
    "NORM.DIST",
    "NORM.INV",
    "NORM.S.DIST",
    "NORM.S.INV",
    "NUMBERVALUE",
    "PDURATION",
    "PERCENTILE.EXC",
    "PERCENTILE.INC",
    "PERCENTOF",
    "PERCENTRANK.EXC",
    "PERCENTRANK.INC",
    "PERMUTATIONA",
    "PHI",
    "PIVOTBY",
    "POISSON.DIST",
    "QUARTILE.EXC",
    "QUARTILE.INC",
    "RANDARRAY",
    "RANK.AVG",
    "RANK.EQ",
    "REDUCE",
    "REGEXEXTRACT",
    "REGEXREPLACE",
    "REGEXTEST",
    "RRI",
    "SCAN",
    "SEC",
    "SECH",
    "SEQUENCE",
    "SHEET",
    "SHEETS",
    "SKEW.P",
    "SORTBY",
    "STDEV.P",
    "STDEV.S",
    "STOCKHISTORY",
    "SWITCH",
    "T.DIST",
    "T.DIST.2T",
    "T.DIST.RT",
    "T.INV",
    "T.INV.2T",
    "T.TEST",
    "TAKE",
    "TEXTAFTER",
    "TEXTBEFORE",
    "TEXTJOIN",
    "TEXTSPLIT",
    "TOCOL",
    "TOROW",
    "TRIMRANGE",
    "UNICHAR",
    "UNICODE",
    "UNIQUE",
    "VALUETOTEXT",
    "VAR.P",
    "VAR.S",
    "VSTACK",
    "WEBSERVICE",
    "WEIBULL.DIST",
    "WRAPCOLS",
    "WRAPROWS",
    "XLOOKUP",
    "XMATCH",
    "XOR",
    "Z.TEST",
]
_XLWS = ["FILTER", "SORT"]

FUTURE_FUNCTIONS: dict[str, str] = {
    **dict.fromkeys(_XLFN, "_xlfn."),
    **dict.fromkeys(_XLWS, "_xlfn._xlws."),
}


# _xlfn.SINGLE(), which Excel stores for "@", keeps its prefix: SINGLE alone is not a function.
_PREFIXES = re.compile(r"^(@*)(?!_xlfn\.SINGLE\()(?:_xl(?:fn|ws|pm)\.)+")
_COLUMN = re.compile(r"\$?[A-Za-z]{1,3}")


@dataclass
class _Call:
    """A call or array constant that is not closed yet, with the names it has declared so far."""

    name: str
    argument: list[Token] = field(default_factory=list)
    position: int = 0
    pending: str | None = None
    names: set[str] = field(default_factory=set)

    def end_argument(self) -> bool:
        """Note the name that an argument, other than the last, declares, and prefix it.

        Returns whether the prefix was missing.
        """
        parts = [token for token in self.argument if token.type != Token.WSPACE]
        names_position = self.name == "LAMBDA" or (self.name == "LET" and self.position % 2 == 0)
        if self.pending is not None:  # A name of LET can be used only after its value.
            self.names.add(self.pending)
            self.pending = None
        self.argument = []
        self.position += 1
        if not (names_position and len(parts) == 1 and parts[0].subtype == Token.RANGE):
            return False
        written = parts[0].value
        name = written.removeprefix("_xlpm.")
        parts[0].value = f"_xlpm.{name}"
        if self.name == "LET":
            self.pending = name.casefold()
        else:
            self.names.add(name.casefold())
        return name == written


def add_prefixes(formula: str) -> str:
    """Return the formula with the storage prefixes Excel expects on functions and LET names."""
    tokenizer = FormulaTokenizer(formula)
    changed = False
    calls: list[_Call] = []
    for token in tokenizer.items:
        if calls:
            calls[-1].argument.append(token)
        if token.subtype == Token.RANGE or (
            token.type == Token.FUNC and token.subtype == Token.OPEN
        ):
            called = _called(token)
            stored = _mark_names(token.value, calls)
            if prefix := FUTURE_FUNCTIONS.get(called):
                start = len(stored) - len(called) - 1
                stored = stored[:start] + prefix + stored[start:]
            changed = changed or stored != token.value
            token.value = stored
            if token.type == Token.FUNC:
                calls.append(_Call(_PREFIXES.sub("", called.lower()).upper()))
        elif token.type == Token.ARRAY and token.subtype == Token.OPEN:
            calls.append(_Call(""))
        elif token.type in (Token.FUNC, Token.ARRAY) and calls:
            calls.pop()
        elif token.type == Token.SEP and token.subtype == Token.ARG and calls:
            calls[-1].argument.pop()
            changed = calls[-1].end_argument() or changed
    return tokenizer.render() if changed else formula


def remove_prefixes(formula: str) -> str:
    """Return the formula as Excel shows it, without the prefixes `add_prefixes` adds."""
    tokenizer = FormulaTokenizer(formula)
    for token in tokenizer.items:
        if token.type == Token.FUNC or token.subtype == Token.RANGE:
            parts = split_top_level(token.value, ":")
            token.value = ":".join(
                part if "!" in part else _PREFIXES.sub(r"\1", part) for part in parts
            )
    return tokenizer.render()


def _called(token: Token) -> str:
    """The upper-case name of the function a token calls, if any: the tokenizer reads
    ``A1:IFS(`` and ``@IFS(`` as one token."""
    if token.type != Token.FUNC:
        return ""
    return token.value.removesuffix("(").rpartition(":")[2].lstrip("@").upper()


def _mark_names(text: str, calls: list[_Call]) -> str:
    """Prefix the declared names in a token, which can be a whole range such as ``@a:b``."""
    parts = split_top_level(text, ":")
    marked = []
    in_columns = False
    for part, following in zip(parts, [*parts[1:], ""], strict=True):
        name = part.lstrip("@")
        declared = _is_declared(name, calls)
        if in_columns:
            in_columns = False
        elif (
            _is_column(split_top_level(name, "!")[-1])
            and _is_column(following)
            and not (declared and _is_declared(following, calls))
        ):
            in_columns = True  # "A:B" are columns, unless both are names
        elif declared:
            part = f"{part.removesuffix(name)}_xlpm.{name}"
        marked.append(part)
    return ":".join(marked)


def _is_column(text: str) -> bool:
    return (
        _COLUMN.fullmatch(text) is not None
        and column_index_from_string(text.removeprefix("$")) <= MAX_COLUMN
    )


def _is_declared(name: str, calls: list[_Call]) -> bool:
    if name.endswith("("):
        name = name.removesuffix("(")
        if name.upper() in KNOWN_FUNCTIONS or name.upper() in FUTURE_FUNCTIONS:
            return False
    return any(name.casefold() in call.names for call in calls)


def display_formula(formula: str) -> str:
    """Return the formula as a user types it: no storage prefixes, spill references as ``A1#``."""
    # The tokenizer renders runs of spaces and line breaks differently, so those take its path.
    plain = formula.isprintable() and "  " not in formula
    if plain and "_xl" not in formula and "ANCHORARRAY" not in formula.upper():
        return formula
    try:
        return show_spills(remove_prefixes(formula))
    except TokenizerError:  # text that merely starts with "=", or a formula Excel would reject
        return formula


def display_operand(operand: str) -> str:
    """`display_formula` for names and rule operands, which are stored without the "="."""
    return display_formula(f"={operand}")[1:]
