"""Which formulas Excel stores as dynamic array formulas.

Excel saves a formula with ``t="array"`` and the dynamic array metadata when evaluating it
the modern way gives another answer than the old one, which reduced a range to one value
at the formula's own row or column. That is the case when the formula can return several
values, when an operator or a function that expects single values receives a range, and
for functions that only exist for arrays. The rules come from what Excel itself writes.
"""

from collections.abc import Callable, Sequence
from functools import lru_cache

from excel_mcp import plain_refs
from excel_mcp.calc import functions as functions
from excel_mcp.calc.parser import (
    MAX_FORMULA_LENGTH,
    ArrayLiteral,
    Binary,
    Call,
    Literal,
    Name,
    Node,
    Percent,
    Ref,
    TableRef,
    Unary,
    left_chain,
    parse,
)
from excel_mcp.calc.registry import FUNCTIONS
from excel_mcp.calc.values import UncalculableError

# Functions whose result is an array, so a formula that ends in one spills.
_ARRAYS = frozenset(
    [
        "ANCHORARRAY",
        "SORT",
        "SORTBY",
        "UNIQUE",
        "FILTER",
        "SEQUENCE",
        "RANDARRAY",
        "TRANSPOSE",
        "TAKE",
        "DROP",
        "CHOOSECOLS",
        "CHOOSEROWS",
        "HSTACK",
        "VSTACK",
        "TOCOL",
        "TOROW",
        "WRAPCOLS",
        "WRAPROWS",
        "EXPAND",
        "TEXTSPLIT",
        "MMULT",
        "MINVERSE",
        "MUNIT",
        "FREQUENCY",
        "LINEST",
        "LOGEST",
        "TREND",
        "GROWTH",
        "MAP",
        "BYROW",
        "BYCOL",
        "SCAN",
        "MAKEARRAY",
    ]
)
# Functions that need array evaluation even when another function consumes their result.
_EVALUATED_AS_ARRAYS = frozenset(
    ["TRANSPOSE", "MAP", "BYROW", "BYCOL", "REDUCE", "SCAN", "MAKEARRAY"]
)
# Arguments (by position) that are single values although the function reads ranges.
SINGLE_VALUES: dict[str, Sequence[int]] = {
    "LARGE": (1,),
    "SMALL": (1,),
    "COUNTIF": (1,),
    "COUNTIFS": range(1, 255, 2),
    "SUMIF": (1,),
    "SUMIFS": range(2, 255, 2),
    "AVERAGEIF": (1,),
    "AVERAGEIFS": range(2, 255, 2),
    "MAXIFS": range(2, 255, 2),
    "MINIFS": range(2, 255, 2),
    "RANK": (0, 2),
    "RANK.AVG": (0, 2),
    "RANK.EQ": (0, 2),
    "PERCENTILE": (1,),
    "PERCENTILE.EXC": (1,),
    "PERCENTILE.INC": (1,),
    "QUARTILE": (1,),
    "QUARTILE.EXC": (1,),
    "QUARTILE.INC": (1,),
    "PERCENTRANK": (1, 2),
    "PERCENTRANK.EXC": (1, 2),
    "PERCENTRANK.INC": (1, 2),
    "TRIMMEAN": (1,),
    "FORECAST": (0,),
    "FORECAST.LINEAR": (0,),
    "PROB": (2, 3),
    "T.TEST": (2, 3),
    "TTEST": (2, 3),
    "Z.TEST": (1, 2),
    "ZTEST": (1, 2),
    "IRR": (1,),
    "MIRR": (1, 2),
    "NPV": (0,),
    "NETWORKDAYS.INTL": (2,),
    "WORKDAY.INTL": (2,),
    "INDEX": (1, 2),
    "MATCH": (0, 2),
    "XMATCH": (0,),
    "VLOOKUP": (0, 2, 3),
    "HLOOKUP": (0, 2, 3),
    "LOOKUP": (0,),
    "XLOOKUP": (0,),
    "TEXTJOIN": (1,),
    "ISFORMULA": (0,),
}
_CHOOSING = frozenset(["IF", "IFS", "IFERROR", "IFNA", "SWITCH", "CHOOSE"])
_PASSING_THROUGH = frozenset(["N", "T"])

NameResolver = Callable[[Name], str | None]


def is_dynamic_array(formula: str, resolve: NameResolver) -> bool:
    """Whether Excel would store ``formula`` (starting with ``=``) as a dynamic array formula."""
    if len(formula) > MAX_FORMULA_LENGTH:
        return False
    pattern = plain_refs.topology(formula)
    if pattern is not None and (cached := _plain_is_dynamic(pattern)) is not None:
        return cached
    try:
        tree = parse(formula, function_ranges=True)
    except UncalculableError:
        return False
    analysis = _Analysis(resolve)
    return analysis.array(tree, {}) or analysis.needs_arrays


@lru_cache(maxsize=4096)
def _plain_is_dynamic(pattern: str) -> bool | None:
    """Dynamic-array result for a plain formula topology, or None if it resolves a defined name."""
    try:
        tree = parse(pattern, function_ranges=True)
    except UncalculableError:
        return False
    used_name = False

    def resolve(_: Name) -> str | None:
        nonlocal used_name
        used_name = True
        return None

    analysis = _Analysis(resolve)
    result = analysis.array(tree, {}) or analysis.needs_arrays
    return None if used_name else result


class _Analysis:
    def __init__(self, resolve: NameResolver) -> None:
        self.resolve = resolve
        self.needs_arrays = False
        self.depth = 0
        # Per name and depth: its shape and whether it needs array evaluation. Names built
        # from names would otherwise be analysed once per use, exponentially often.
        self.names: dict[tuple[str | None, str, int], tuple[bool, bool]] = {}

    def array(self, node: Node, scope: dict[str, bool]) -> bool:
        """Whether the node can hold several values; notes where that requires array evaluation."""
        match node:
            case Ref():
                return _is_range(node)
            case TableRef(ref):
                return not (
                    ref.items == ("#This Row",) and ref.first is not None and ref.last is None
                )
            case ArrayLiteral(rows):
                return len(rows) > 1 or any(len(row) > 1 for row in rows)
            case Name():
                return self._name(node, scope)
            case Unary(_, operand) | Percent(operand):
                return self._operator(self.array(operand, scope))
            case Binary():
                base, chain = left_chain(node)
                shape = self.array(base, scope)
                for step in chain:
                    right = self.array(step.right, scope)
                    # The common cells of two ranges are a range, and need no array evaluation.
                    if step.op == " ":
                        shape = shape or right
                    elif step.op == ":":
                        shape = not (isinstance(base, Call) and base.name.startswith("@"))
                    else:
                        shape = self._operator(shape, right)
                return shape
            case Call():
                return self._call(node, scope)
        return False

    def _operator(self, *operands: bool) -> bool:
        if any(operands):
            self.needs_arrays = True
        return any(operands)

    def _name(self, node: Name, scope: dict[str, bool]) -> bool:
        if node.name.casefold() in scope:
            return scope[node.name.casefold()]
        if "_xlpm." in node.name and not node.name.startswith("@"):
            return True  # a range from or to a name of LET or LAMBDA, such as "_xlpm.a:A3"
        known = (node.sheet, node.name.casefold(), self.depth)
        if known in self.names:
            shape, needs = self.names[known]
            self.needs_arrays = self.needs_arrays or needs
            return shape
        outer, self.needs_arrays = self.needs_arrays, False
        shape = self._analysed(node)
        self.names[known] = (shape, self.needs_arrays)
        self.needs_arrays = outer or self.needs_arrays
        return shape

    def _analysed(self, node: Name) -> bool:
        text = self.resolve(node)
        if text is None or self.depth >= 4:
            return False
        self.depth += 1
        try:
            return self.array(parse("=" + text), {})
        except UncalculableError:
            return False
        finally:
            self.depth -= 1

    def _call(self, node: Call, scope: dict[str, bool]) -> bool:
        name = node.name
        if name == "LET":
            return self._let(node, scope)
        shapes = [self.array(argument, scope) for argument in node.args]
        if ":" in name:  # a range to the result of a function, such as "A1:INDEX(...)"
            return not name.startswith("@")
        spec = FUNCTIONS.get(name)
        if name in _EVALUATED_AS_ARRAYS or (name in ("ROW", "COLUMN") and any(shapes)):
            self.needs_arrays = True
        if name in _ARRAYS or name in ("ROW", "COLUMN"):
            return name in _ARRAYS or any(shapes)
        if name in SINGLE_VALUES and any(shapes[i] for i in SINGLE_VALUES[name] if i < len(shapes)):
            self.needs_arrays = True
            return True
        if name in _CHOOSING:
            if _decided_by_range(node, shapes):
                self.needs_arrays = True
            return any(shapes)
        if name == "INDEX":
            return _index_returns_array(node)
        if name == "OFFSET":
            return any(not _is_one(a) for a in node.args[3:5]) if len(node.args) > 3 else False
        if name == "XLOOKUP":
            return _xlookup_returns_array(node, shapes)
        if spec is not None and spec.kind in ("scalar", "check") and name not in _PASSING_THROUGH:
            if any(shapes):
                self.needs_arrays = True
            return any(shapes)
        return False

    def _let(self, node: Call, scope: dict[str, bool]) -> bool:
        inner = dict(scope)
        for position in range(0, len(node.args) - 1, 2):
            variable = node.args[position]
            if isinstance(variable, Name):
                inner[variable.name.casefold()] = self.array(node.args[position + 1], inner)
        return self.array(node.args[-1], inner)


def _is_range(node: Ref) -> bool:
    return None in (node.top, node.bottom, node.left, node.right) or (
        node.top != node.bottom or node.left != node.right
    )


def _is_one(node: Node) -> bool:
    return isinstance(node, Literal) and node.value in (1, None)


def _is_zero(node: Node) -> bool:
    return isinstance(node, Literal) and node.value == 0 and node.value is not None


def _decided_by_range(node: Call, shapes: list[bool]) -> bool:
    """Whether a choosing function gets a range where it takes a single value.

    IFERROR and IFNA take single values only. The others pass on a range that they choose, and
    an array that decides, unlike a range, does so for each element in ordinary formulas too.
    """
    if node.name in ("IFERROR", "IFNA"):
        return any(shapes)
    return any(
        shape and _decides(node.name, position, len(shapes)) and not _is_array_value(argument)
        for position, (shape, argument) in enumerate(zip(shapes, node.args, strict=True))
    )


def _decides(name: str, position: int, count: int) -> bool:
    """Whether the argument decides what IF, IFS, SWITCH or CHOOSE returns."""
    if name == "SWITCH":
        return position == 0 or (position % 2 == 1 and position < count - 1)
    return position % 2 == 0 if name == "IFS" else position == 0


def _is_array_value(node: Node) -> bool:
    return isinstance(node, ArrayLiteral) or (isinstance(node, Call) and node.name in _ARRAYS)


def _index_returns_array(node: Call) -> bool:
    """INDEX gives a whole row or column when an index is 0."""
    return any(_is_zero(argument) for argument in node.args[1:3])


def _xlookup_returns_array(node: Call, shapes: list[bool]) -> bool:
    if shapes and shapes[0]:
        return True
    if len(node.args) < 3 or not (isinstance(node.args[1], Ref) and isinstance(node.args[2], Ref)):
        return False
    searched, returned = node.args[1], node.args[2]
    if searched.left == searched.right:
        return returned.left != returned.right
    return returned.top != returned.bottom
