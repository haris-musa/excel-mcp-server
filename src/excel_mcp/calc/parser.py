"""Formula text to syntax tree, using openpyxl's tokenizer."""

import re
from collections.abc import Callable
from dataclasses import dataclass

from openpyxl.formula.tokenizer import Token, TokenizerError
from openpyxl.utils.cell import column_index_from_string

from excel_mcp.calc.values import ERRORS, REF, UncalculableError, number_literal
from excel_mcp.formula_tokens import FormulaTokenizer, split_top_level
from excel_mcp.range_ends import range_ends
from excel_mcp.refs import MAX_COLUMN, MAX_ROW, row_number
from excel_mcp.structured import StructuredRef, parse_structured

MAX_NESTING = 64  # Excel's limit on nested function calls
MAX_FORMULA_LENGTH = 8192


@dataclass(frozen=True)
class Literal:
    value: float | str | bool | None


@dataclass(frozen=True)
class ErrorLiteral:
    code: str


@dataclass(frozen=True)
class Ref:
    """A rectangle; bounds are None for whole-row or whole-column references."""

    sheets: tuple[str, ...]
    top: int | None
    left: int | None
    bottom: int | None
    right: int | None
    relative: bool


@dataclass(frozen=True)
class TableRef:
    """A part of a table; the engine replaces it by the cells it covers."""

    ref: StructuredRef


@dataclass(frozen=True)
class Name:
    sheet: str | None
    name: str


@dataclass(frozen=True)
class Unary:
    op: str
    operand: "Node"


@dataclass(frozen=True)
class Percent:
    operand: "Node"


@dataclass(frozen=True)
class Binary:
    op: str
    left: "Node"
    right: "Node"


@dataclass(frozen=True)
class Call:
    name: str
    args: tuple["Node", ...]
    prefixed: bool


@dataclass(frozen=True)
class ArrayLiteral:
    rows: tuple[tuple["Node", ...], ...]


Node = (
    Literal | ErrorLiteral | Ref | TableRef | Name | Unary | Percent | Binary | Call | ArrayLiteral
)


def children(node: Node) -> tuple[Node, ...]:
    """The nodes a node is made of, in the order they are written."""
    match node:
        case Unary(_, operand) | Percent(operand):
            return (operand,)
        case Binary(_, left, right):
            return (left, right)
        case Call():
            return node.args
        case ArrayLiteral(rows):
            return tuple(item for row in rows for item in row)
    return ()


def size(node: Node) -> int:
    """How many nodes a tree has, counted without recursion."""
    count, pending = 0, [node]
    while pending:
        count += 1
        pending.extend(children(pending.pop()))
    return count


def left_chain(node: Binary) -> tuple[Node, list[Binary]]:
    """The innermost left operand of a run of operators, and the operators from there out.

    A formula such as ``=A1+A1+...`` is a tree as deep as it is long; walking it by recursion
    would overflow the stack, so every walk over it loops over this chain instead.
    """
    chain: list[Binary] = []
    current: Node = node
    while isinstance(current, Binary):
        chain.append(current)
        current = current.left
    chain.reverse()
    return current, chain


_PRECEDENCE = {
    "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1,
    "&": 2,
    "+": 3, "-": 3,
    "*": 4, "/": 4,
    "^": 5,
    " ": 6,
}  # fmt: skip
_CELL = r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)"
_RANGE = re.compile(rf"{_CELL}(:{_CELL})?", re.ASCII)
_COLUMNS = re.compile(r"(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})")
_ROWS = re.compile(r"(\$?)(\d+):(\$?)(\d+)", re.ASCII)
_FUNCTION_PREFIXES = ("_xlfn.", "_xlws.", "_xlpm.", "_xludf.", "_xleta.")
# Also after an operator that is read as part of the name, as in "@_xlfn.UNIQUE".
_STORAGE_PREFIXES = re.compile(r"(^|[:@])(?:_XL(?:FN|WS|PM|UDF|ETA)\.)+")


def parse(formula: str, *, open_ranges: bool = False) -> Node:
    """The syntax tree of a formula. A range that starts with a function, as in
    ``INDEX(...):A9``, or has an end that LET or LAMBDA names cannot be calculated;
    ``open_ranges`` gives its tree anyway."""
    if len(formula) > MAX_FORMULA_LENGTH:
        raise UncalculableError("formula too long")
    try:
        tokens = _with_intersections(FormulaTokenizer(formula).items)
    except TokenizerError:
        raise UncalculableError("unparseable formula") from None
    parser = _Parser(tokens, open_ranges)
    node = parser.expression(0)
    if parser.position != len(tokens):
        raise UncalculableError("unparseable formula")
    return node


def _with_intersections(items: list[Token]) -> list[Token]:
    """The tokens without white space, except that a space between two operands is the
    intersection operator."""
    tokens: list[Token] = []
    for index, token in enumerate(items):
        if token.type != Token.WSPACE:
            tokens.append(token)
            continue
        following = next((t for t in items[index + 1 :] if t.type != Token.WSPACE), None)
        if tokens and following and _ends_operand(tokens[-1]) and _starts_operand(following):
            tokens.append(Token(" ", Token.OP_IN))
    return tokens


def _ends_operand(token: Token) -> bool:
    return token.type in (Token.OPERAND, Token.OP_POST) or (
        token.type in (Token.FUNC, Token.PAREN, Token.ARRAY) and token.subtype == Token.CLOSE
    )


def _starts_operand(token: Token) -> bool:
    return token.type == Token.OPERAND or (
        token.type in (Token.FUNC, Token.PAREN, Token.ARRAY) and token.subtype == Token.OPEN
    )


class _Parser:
    def __init__(self, tokens: list[Token], open_ranges: bool) -> None:
        self.tokens = tokens
        self.open_ranges = open_ranges
        self.position = 0
        self.depth = 0

    def enter(self) -> None:
        self.depth += 1
        if self.depth > MAX_NESTING:
            raise UncalculableError(f"formula nested more than {MAX_NESTING} levels")

    def nested(self, build: Callable[[], Node]) -> Node:
        self.enter()
        try:
            return build()
        finally:
            self.depth -= 1

    def peek(self) -> Token | None:
        return self.tokens[self.position] if self.position < len(self.tokens) else None

    def take(self) -> Token:
        token = self.peek()
        if token is None:
            raise UncalculableError("unparseable formula")
        self.position += 1
        return token

    def expression(self, minimum: int) -> Node:
        left = self.unary()
        while (token := self.peek()) and token.type == Token.OP_IN:
            if token.value == ",":
                break  # separates the areas of a union inside parentheses
            precedence = _PRECEDENCE.get(token.value)
            if precedence is None:
                raise UncalculableError(f"operator {token.value}")
            if precedence < minimum:
                break
            self.take()
            left = Binary(token.value, left, self.expression(precedence + 1))
        return left

    def unary(self) -> Node:
        token = self.peek()
        if token and token.type == Token.OP_PRE:
            self.take()
            return self.nested(lambda: Unary(token.value, self.unary()))
        node = self.primary()
        # The tokenizer leaves the ":" after a function in the next token, as in "INDEX(...):A9".
        while (
            self.open_ranges
            and (token := self.peek())
            and token.value.startswith(":")
            and _starts_operand(token)
        ):
            self.tokens[self.position] = Token(token.value[1:], token.type, token.subtype)
            node = Binary(":", node, self.primary())
        outer = self.depth
        while (token := self.peek()) and token.type == Token.OP_POST:
            self.take()
            self.enter()
            node = Percent(node)
        self.depth = outer
        return node

    def primary(self) -> Node:
        token = self.take()
        if token.type == Token.OPERAND:
            if self.open_ranges and is_range_of_names(token.value):
                return Name(None, token.value)
            return _operand(token)
        if token.type == Token.FUNC and token.subtype == Token.OPEN:
            return self.nested(lambda: self.call(token))
        if token.type == Token.PAREN and token.subtype == Token.OPEN:
            return self.nested(self.parenthesized)
        if token.type == Token.ARRAY and token.subtype == Token.OPEN:
            return self.nested(self.array)
        raise UncalculableError("unparseable formula")

    def parenthesized(self) -> Node:
        areas = [self.expression(0)]
        while (token := self.peek()) and token.type == Token.OP_IN and token.value == ",":
            self.take()
            areas.append(self.expression(0))
        self.expect(Token.PAREN)
        return areas[0] if len(areas) == 1 else Call("UNION", tuple(areas), False)

    def expect(self, kind: str) -> None:
        token = self.take()
        if token.type != kind or token.subtype != Token.CLOSE:
            raise UncalculableError("unparseable formula")

    def call(self, token: Token) -> Call:
        raw = token.value.removesuffix("(")
        args: list[Node] = []
        if (nxt := self.peek()) and nxt.type == Token.FUNC and nxt.subtype == Token.CLOSE:
            self.take()
        else:
            while True:
                args.append(self.argument())
                separator = self.take()
                if separator.type == Token.FUNC and separator.subtype == Token.CLOSE:
                    break
                if separator.type != Token.SEP or separator.subtype != Token.ARG:
                    raise UncalculableError("unparseable formula")
        return Call(normalize_name(raw), tuple(args), raw.lower().startswith(_FUNCTION_PREFIXES))

    def argument(self) -> Node:
        token = self.peek()
        if token and (
            token.type == Token.SEP or (token.type == Token.FUNC and token.subtype == Token.CLOSE)
        ):
            return Literal(None)
        return self.expression(0)

    def array(self) -> ArrayLiteral:
        rows: list[list[Node]] = [[]]
        while True:
            rows[-1].append(self.expression(0))
            token = self.take()
            if token.type == Token.ARRAY and token.subtype == Token.CLOSE:
                break
            if token.type == Token.SEP and token.subtype == Token.ROW:
                rows.append([])
            elif token.type != Token.SEP:
                raise UncalculableError("unparseable formula")
        return ArrayLiteral(tuple(tuple(row) for row in rows))


def normalize_name(raw: str) -> str:
    return _STORAGE_PREFIXES.sub(r"\1", raw.upper())


def _operand(token: Token) -> Node:
    text = token.value
    if token.subtype == Token.NUMBER:
        return Literal(number_literal(text))
    if token.subtype == Token.TEXT:
        return Literal(text[1:-1].replace('""', '"'))
    if token.subtype == Token.LOGICAL:
        return Literal(text.upper() == "TRUE")
    if token.subtype == Token.ERROR:
        return ErrorLiteral(text.upper())
    return parse_reference(text)


def is_range_of_names(text: str) -> bool:
    """Whether the text is a range from or to a name of LET or LAMBDA, as ``_xlpm.a:A3``."""
    if "_xlpm." not in text or ":" not in text:
        return False
    parts = [part.lstrip("@") for part in split_top_level(text, ":")]
    return any(part.startswith("_xlpm.") and "!" not in part for part in parts)


def parse_reference(text: str) -> Node:
    if text.upper().endswith("#REF!"):
        return ErrorLiteral(REF.code)
    if is_range_of_names(text):
        raise UncalculableError("range between names or sheets")
    if len(ends := range_ends(text)) > 1 and all(ends):
        return _spanned([parse_reference(end) for end in ends])
    if "[" in text:
        found = parse_structured(text)
        if found is None:
            raise UncalculableError("structured reference")
        return TableRef(found)
    qualifier, body = split_sheet(text)
    if "#" in body:
        raise UncalculableError("structured reference")
    sheets = _sheets(qualifier) if qualifier is not None else ()
    ref = _cells(sheets, body)
    # Letters and digits past the last column or row can be a defined name, such as ZIP1.
    if ref is not None and _on_sheet(ref):
        return ref
    if text.upper() in ERRORS:
        return ErrorLiteral(text.upper())
    return Name(sheets[0] if sheets else None, body.removeprefix("_xlpm."))


def _spanned(ends: list[Node]) -> Node:
    """The range from the first to the last of some references: ``Data!A2:Data!A10``."""
    for end in ends:
        if isinstance(end, ErrorLiteral):
            return end
    areas = [end for end in ends if isinstance(end, Ref) and end.top and end.left]
    if len(areas) < len(ends) or len({str(area.sheets).casefold() for area in areas}) > 1:
        raise UncalculableError("range between names or sheets")
    return Ref(
        areas[0].sheets,
        min(area.top or 1 for area in areas),
        min(area.left or 1 for area in areas),
        max(area.bottom or 1 for area in areas),
        max(area.right or 1 for area in areas),
        any(area.relative for area in areas),
    )


def _cells(sheets: tuple[str, ...], body: str) -> Ref | None:
    if match := _RANGE.fullmatch(body):
        first = match.groups()[:4]
        last = match.groups()[5:9] if match[5] else first
        return _ref(sheets, first, last)
    if match := _COLUMNS.fullmatch(body):
        left, right = sorted(
            (
                column_index_from_string(match[2].upper()),
                column_index_from_string(match[4].upper()),
            )
        )
        relative = not (match[1] and match[3])
        return Ref(sheets, None, left, None, right, relative)
    if match := _ROWS.fullmatch(body):
        top, bottom = sorted((row_number(match[2]), row_number(match[4])))
        relative = not (match[1] and match[3])
        return Ref(sheets, top, None, bottom, None, relative)
    return None


def _on_sheet(ref: Ref) -> bool:
    rows, columns = (ref.top, ref.bottom), (ref.left, ref.right)
    return all(row is None or 1 <= row <= MAX_ROW for row in rows) and all(
        column is None or column <= MAX_COLUMN for column in columns
    )


def _ref(sheets: tuple[str, ...], first: tuple[str, ...], last: tuple[str, ...]) -> Ref:
    relative = not all((first[0], first[2], last[0], last[2]))
    rows = sorted((row_number(first[3]), row_number(last[3])))
    cols = sorted(
        (
            column_index_from_string(first[1].upper()),
            column_index_from_string(last[1].upper()),
        )
    )
    return Ref(sheets, rows[0], cols[0], rows[1], cols[1], relative)


def split_sheet(text: str) -> tuple[str | None, str]:
    quoted = False
    cut = -1
    for index, character in enumerate(text):
        if character == "'":
            quoted = not quoted
        elif character == "!" and not quoted:
            cut = index
    if cut < 0:
        return None, text
    return text[:cut], text[cut + 1 :]


def _sheets(qualifier: str) -> tuple[str, ...]:
    name = qualifier
    if len(name) > 1 and name.startswith("'") and name.endswith("'"):
        name = name[1:-1].replace("''", "'")
    if name.startswith("["):
        raise UncalculableError("reference to another workbook")
    return (name,)
