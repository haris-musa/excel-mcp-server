"""Formula safety policy.

Every formula the server writes (cell values, conditional formats, data
validation rules) passes through `check_formula`. Formulas are tokenized with
openpyxl's Excel tokenizer rather than matched with regular expressions, and
anything that cannot be tokenized is rejected. A bracket in a column name (``T['[]``)
ends a reference elsewhere for openpyxl than for Excel, so such a formula has to pass as both
read it.

Blocked are functions that reach the network or other programs, Excel 4.0
macro functions (`excel_mcp.xlm`) and DDE links. HYPERLINK is allowed with a
literal link only. INDIRECT, CELL and INFO are allowed: they only read the
open workbook and the host, and without a function that sends data out there
is nothing to leak it with.
A reference may only name sheets of the workbook it is written to: anything
else before a "!" (a file, a path, a URL, "[1]") points at another workbook.
"""

import re
from collections.abc import Iterable, Iterator
from functools import lru_cache

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError

from excel_mcp import plain_refs
from excel_mcp.errors import InvalidFormulaError, UnsafeFormulaError
from excel_mcp.formula_syntax import check_syntax, invalid_formula
from excel_mcp.formula_tokens import FormulaTokenizer, split_top_level
from excel_mcp.refs import COLUMN, ROW
from excel_mcp.spill import store_spills
from excel_mcp.text import quoted
from excel_mcp.xlfn import add_prefixes
from excel_mcp.xlm import is_macro_function

BLOCKED_FUNCTIONS = frozenset(
    {
        # Network access
        "WEBSERVICE",
        "FILTERXML",
        "IMAGE",
        "STOCKHISTORY",
        "TRANSLATE",
        "DETECTLANGUAGE",
        "COPILOT",
        "PY",
        # Text files, also from the web
        "IMPORTCSV",
        "IMPORTTEXT",
        # Google Sheets network functions, for files opened there
        "IMPORTDATA",
        "IMPORTFEED",
        "IMPORTHTML",
        "IMPORTRANGE",
        "IMPORTXML",
        # External programs and data connections
        "RTD",
        "DDE",
        "CALL",
        "REGISTER",
        "REGISTER.ID",
        "SQL.REQUEST",
        "CUBEKPIMEMBER",
        "CUBEMEMBER",
        "CUBEMEMBERPROPERTY",
        "CUBERANKEDMEMBER",
        "CUBESET",
        "CUBESETCOUNT",
        "CUBEVALUE",
    }
)

# Brackets and slashes make a link point into another workbook or file.
_LINK_ESCAPES = re.compile(r"[\\[\]]|://")
_RANGE_START = re.compile(rf"(?!(?i:true|false)\Z)(?:\$?{COLUMN}\$?{ROW}|[^\W\d][\w.]*)")
_FUNCTION_PREFIXES = ("_XLFN.", "_XLWS.", "_XLUDF.", "_XLETA.")


def normalize_function_name(token_value: str) -> str:
    """Reduce a function or name token to the bare function name Excel would call.

    ``@_xlfn._xlfn.webservice(``, ``_xleta.WEBSERVICE`` (a function passed by
    name to MAP or BYROW), ``Sheet1!WEBSERVICE`` and ``A1:WEBSERVICE(`` all
    become ``WEBSERVICE``.
    """
    name = token_value.removesuffix("(").strip().upper()
    if token_value.endswith("("):
        # A call can follow a range operator. Range tokens keep their colon,
        # because PY, DDE and RTD are also column names, as in "A:PY".
        name = name.rpartition(":")[2]
    name = name.rpartition("!")[2].strip().lstrip("@")
    while name.startswith(_FUNCTION_PREFIXES):
        name = name.split(".", 1)[1]
    return name


def check_formula(formula: str, sheet_names: Iterable[str]) -> None:
    """Raise unless ``formula`` (starting with ``=``) is valid Excel syntax and allowed.

    Raises `InvalidFormulaError` for syntax and `UnsafeFormulaError` for the safety policy.
    ``sheet_names`` are the sheets of the workbook the formula is written to.
    """
    if not formula.startswith("="):
        raise InvalidFormulaError(f"Formula must start with '=': {formula!r}.")
    tokens = _tokenize(formula)
    sheets = {name.casefold(): name for name in sheet_names}
    _check_tokens(tokens, sheets)
    if "'" in formula and "[" in formula:
        _check_tokens(_tokens_with_plain_brackets(formula, tokens), sheets)
    check_syntax(formula, tokens)


def _check_tokens(tokens: list[Token], sheets: dict[str, str]) -> None:
    for index, token in enumerate(tokens):
        _check_token(token, sheets)
        if (arguments := _call_arguments(tokens, index)) is not None:
            _check_call(normalize_function_name(token.value), tokens[arguments:], sheets)


def _tokenize(formula: str) -> list[Token]:
    try:
        return FormulaTokenizer(store_spills(formula)).items
    except TokenizerError as error:
        reason = str(error).removesuffix(f" in {formula!r}").removesuffix(f" in {formula}")
        if "parsing string" in reason:
            reason = "unterminated text, close it with a quote"
        raise invalid_formula(formula, reason) from None
    except IndexError:
        raise invalid_formula(formula, "unmatched ')'") from None


def _tokens_with_plain_brackets(formula: str, tokens: list[Token]) -> list[Token]:
    """The formula as read without the escapes in column names.

    It cannot be read so if a name holds an unmatched bracket, as in ``T[x'[]``. That is fine
    as long as nothing in brackets looks like a call, another sheet or workbook, or a DDE link.
    """
    try:
        return Tokenizer(store_spills(formula)).items
    except (TokenizerError, IndexError):
        for token in tokens:
            _, _, columns = token.value.partition("[")
            if token.subtype != Token.TEXT and set(columns) & set("(!|"):
                raise invalid_formula(
                    formula, "with an unmatched bracket in a column name, no name can hold ( ! or |"
                ) from None
        return tokens


def storable_formula(formula: str, sheet_names: Iterable[str]) -> str:
    """Check a formula and return it as it is stored in a file (see `add_prefixes`).

    Every formula that is written anywhere in a workbook goes through here.
    """
    pattern = plain_refs.shape(formula)
    if pattern is not None and _is_plain_and_allowed(pattern):
        return formula
    check_formula(formula, sheet_names)
    return add_prefixes(store_spills(formula))


@lru_cache(maxsize=4096)
def _is_plain_and_allowed(pattern: str) -> bool:
    """Whether formulas of this shape pass the check and need no prefixes.

    Which cells a plain formula refers to cannot change the outcome, so a sheet with hundreds
    of thousands of formulas filled down from a few is checked a few times, not that often.
    A formula that does not pass is checked again as itself, to raise its own error.
    """
    try:
        check_formula(pattern, ())
    except (InvalidFormulaError, UnsafeFormulaError):
        return False
    return add_prefixes(pattern) == pattern


def storable_operand(operand: str, sheet_names: Iterable[str]) -> str:
    """`storable_formula` for rule operands and names, which are stored without the "="."""
    return storable_formula(f"={operand.removeprefix('=')}", sheet_names).removeprefix("=")


def _check_token(token: Token, sheets: dict[str, str]) -> None:
    if "|" in token.value and token.subtype != Token.TEXT:
        raise UnsafeFormulaError("DDE links ('|') are not allowed in formulas.")
    # A blocked name is rejected even without its "(": the tokenizer reads
    # "=WEBSERVICE (A1)" as a name followed by a parenthesis.
    is_function = token.type == Token.FUNC and token.subtype == Token.OPEN
    if not (is_function or token.subtype == Token.RANGE):
        return
    _check_name(normalize_function_name(token.value))
    for name in _passed_by_name(token.value):
        _check_name(name)
        _check_call(name, [], sheets)
    # The ":" of "INDEX(...):Sheet1!A3" starts the token.
    _check_qualifiers(_after_start(token.value.removeprefix(":"), sheets), sheets)


def _check_name(name: str) -> None:
    if name in BLOCKED_FUNCTIONS:
        raise UnsafeFormulaError(
            f"Function {name} is not allowed because it can access files, the network or other "
            "programs."
        )


def _passed_by_name(reference: str) -> Iterator[str]:
    """The functions a token passes to MAP and its relatives, such as ``@_xleta.SUM``."""
    for part in reference.upper().split(":"):
        _, passed, name = part.rpartition("_XLETA.")
        if passed:
            yield normalize_function_name(name.replace("_XLPM.", ""))


def _after_start(reference: str, sheets: dict[str, str]) -> str:
    """What follows the cells and names a range starts at: ``Data!A10`` of ``A2:Data!A10``.

    Anything else before a ":" has to be a sheet: Excel reads ``5:Data!A1`` as a link to
    another workbook, and cannot open a file with ``TRUE:Data!A1``.
    """
    start, colon, rest = reference.partition(":")
    while colon and _RANGE_START.fullmatch(start) and start.casefold() not in sheets:
        name = normalize_function_name(start)
        if name in BLOCKED_FUNCTIONS or name != start.upper():  # a function, as _xleta.NAME
            break
        reference = rest
        start, colon, rest = reference.partition(":")
    return reference


def _check_qualifiers(reference: str, sheets: dict[str, str]) -> None:
    for qualifier in _qualifiers(reference):
        # Sheet names are case-insensitive, and a 3D reference spans "First:Last".
        for sheet in qualifier.split(":"):
            if sheet.casefold() not in sheets:
                raise UnsafeFormulaError(
                    f"{sheet!r} in {reference!r} is not a sheet of this workbook, and "
                    "references to other workbooks are not allowed. "
                    f"Sheets: {quoted(sheets.values())}."
                )


def _call_arguments(tokens: list[Token], index: int) -> int | None:
    """Where the arguments of a call start, if the token at ``index`` names the function called.

    Names are only checked as calls when they are followed by "(" (the tokenizer reads
    "=FILES (A1)" as a name and a parenthesis).
    """
    token = tokens[index]
    if token.type == Token.FUNC and token.subtype == Token.OPEN:
        return index + 1
    if token.subtype != Token.RANGE:
        return None
    following = next(
        (i for i in range(index + 1, len(tokens)) if tokens[i].type != Token.WSPACE), None
    )
    if following is None or tokens[following].type != Token.PAREN:
        return None
    return following + 1 if tokens[following].subtype == Token.OPEN else None


def _check_call(name: str, arguments: list[Token], sheets: dict[str, str]) -> None:
    if is_macro_function(name):
        raise UnsafeFormulaError(
            f"Function {name} is an Excel 4.0 macro function, which can read files, other "
            "workbooks or the application, and is not allowed."
        )
    if name == "HYPERLINK":
        _check_hyperlink(arguments, sheets)


def _check_hyperlink(arguments: list[Token], sheets: dict[str, str]) -> None:
    """Only a literal link can be clicked safely: one built from cell values could leak them."""
    first = [token for token in arguments if token.type != Token.WSPACE][:2]
    literal = len(first) == 2 and first[0].subtype == Token.TEXT
    if literal and first[1].subtype in (Token.ARG, Token.CLOSE):
        target = first[0].value[1:-1].replace('""', '"')
        if target.lower().startswith(("http://", "https://", "mailto:")):
            return
        if target.startswith("#") and not _LINK_ESCAPES.search(target):
            _check_qualifiers(target[1:], sheets)
            return
    raise UnsafeFormulaError(
        'HYPERLINK is not allowed unless its link is a literal text starting with "http://", '
        '"https://", "mailto:" or "#" (a place in this workbook, e.g. "#Sheet2!A1"). '
        "A link built from cells could send their contents to another server."
    )


def _qualifiers(reference: str) -> Iterator[str]:
    """The unquoted names before each "!" in a reference, e.g. "My Sheet" in "'My Sheet'!A1"."""
    parts = split_top_level(reference, ":")
    for previous, part in zip([None, *parts], parts, strict=False):
        *qualifiers, _ = split_top_level(part.removesuffix("#REF!"), "!")
        if not qualifiers:
            continue
        yield from map(unquote, qualifiers)
        # An unquoted 3D reference such as "Sheet1:Sheet3!A1" starts in the part before.
        if previous is not None and len(split_top_level(previous, "!")) == 1:
            yield unquote(previous)


def unquote(name: str) -> str:
    if len(name) > 1 and name.startswith("'") and name.endswith("'"):
        return name[1:-1].replace("''", "'")
    return name
