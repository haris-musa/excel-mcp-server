"""Logical functions."""

from collections.abc import Callable
from typing import TYPE_CHECKING, Any

from excel_mcp.calc.functions.lambdas import lambda_of
from excel_mcp.calc.operators import choose_elementwise
from excel_mcp.calc.parser import Call, Name, Node
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import (
    NA,
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    Scalar,
    UncalculableError,
    Value,
    compare,
    is_number,
    scalar,
    single_cell,
    to_bool,
    to_int,
)

if TYPE_CHECKING:
    from excel_mcp.calc.engine import Engine


def _deciding(engine: "Engine", node: Node) -> Value:
    """An argument that decides what is chosen; an array decides for each of its elements.

    In an ordinary formula a range is reduced to one cell, but an array constant is not.
    """
    return single_cell(engine.operand(node, engine.array_mode))


def _choice(engine: "Engine", node: Node) -> Value:
    """An argument that can be chosen; a range is passed on whole."""
    return engine.eval(node, engine.array_mode)


def _values(engine: "Engine", nodes: tuple[Node, ...], deciding: range) -> list[Value]:
    return [
        _deciding(engine, node) if i in deciding else _choice(engine, node)
        for i, node in enumerate(nodes)
    ]


@function("IF", kind="lazy")
def if_(engine: "Engine", condition: Node, then: Node, otherwise: Node | None = None) -> Value:
    test = _deciding(engine, condition)
    if isinstance(test, Grid):
        no = False if otherwise is None else _choice(engine, otherwise)
        return choose_elementwise(_if, test, _choice(engine, then), no)
    branch = then if to_bool(test) else otherwise
    return False if branch is None else _choice(engine, branch)


def _if(test: Scalar, yes: Scalar, no: Scalar) -> Scalar:
    return yes if to_bool(test) else no


@function("IFS", kind="lazy")
def ifs(engine: "Engine", *pairs: Node) -> Value:
    if len(pairs) % 2:
        raise FormulaError(VALUE)
    for position in range(0, len(pairs), 2):
        test, rest = _deciding(engine, pairs[position]), pairs[position + 1 :]
        if isinstance(test, Grid):
            return choose_elementwise(_ifs, test, *_values(engine, rest, range(1, len(rest), 2)))
        if to_bool(test):
            return _choice(engine, rest[0])
    return NA


def _ifs(*pairs: Scalar) -> Scalar:
    for test, result in zip(pairs[::2], pairs[1::2], strict=True):
        if to_bool(test):
            return result
    return NA


@function("IFERROR", kind="lazy")
def iferror(engine: "Engine", value: Node, fallback: Node) -> Value:
    return _unless(engine, value, fallback, lambda found: isinstance(found, ExcelError))


@function("IFNA", kind="lazy")
def ifna(engine: "Engine", value: Node, fallback: Node) -> Value:
    return _unless(engine, value, fallback, lambda found: found == NA)


def _unless(
    engine: "Engine", value: Node, fallback: Node, caught: Callable[[Scalar], bool]
) -> Value:
    if not engine.array_mode:
        found = scalar(engine.operand(value, False))
        return scalar(engine.operand(fallback, False)) if caught(found) else found
    result = single_cell(engine.eval(value, True))
    if not isinstance(result, Grid):
        return engine.eval(fallback, True) if caught(result) else result
    return choose_elementwise(
        lambda found, other: other if caught(found) else found,
        result,
        engine.eval(fallback, True),
    )


@function("SWITCH", kind="lazy")
def switch(engine: "Engine", expression: Node, *cases: Node) -> Value:
    target = _deciding(engine, expression)
    if isinstance(target, ExcelError):
        return target
    options = range(0, len(cases) - 1, 2)
    for position in options:
        option = _deciding(engine, cases[position])
        if isinstance(target, Grid) or isinstance(option, Grid):
            return choose_elementwise(_switch, target, *_values(engine, cases, options))
        if _matches(target, option):
            return _choice(engine, cases[position + 1])
    return _choice(engine, cases[-1]) if len(cases) % 2 else NA


def _switch(target: Scalar, *cases: Scalar) -> Scalar:
    for option, result in zip(cases[:-1:2], cases[1::2], strict=True):
        if _matches(target, option):
            return result
    return cases[-1] if len(cases) % 2 else NA


def _matches(target: Scalar, option: Scalar) -> bool:
    for value in (target, option):
        if isinstance(value, ExcelError):
            raise FormulaError(value)
    # SWITCH takes a blank cell for 0, while ``=`` also finds it equal to empty text.
    return compare(0 if target is None else target, 0 if option is None else option) == 0


@function("CHOOSE", kind="lazy")
def choose(engine: "Engine", index: Node, *options: Node) -> Value:
    position = _deciding(engine, index)
    if isinstance(position, Grid):
        return choose_elementwise(_choose, position, *_values(engine, options, range(0)))
    return _choice(engine, options[_offset(position, len(options))])


def _choose(position: Scalar, *options: Scalar) -> Scalar:
    return options[_offset(position, len(options))]


def _offset(position: Scalar, count: int) -> int:
    number = to_int(position)
    if not 1 <= number <= count:
        raise FormulaError(VALUE)
    return number - 1


def _logicals(args: tuple[Value, ...]) -> list[bool]:
    found: list[bool] = []
    for arg in args:
        if isinstance(arg, Grid):
            for item in arg.flat():
                if isinstance(item, ExcelError):
                    raise FormulaError(item)
                if isinstance(item, bool) or is_number(item):
                    found.append(bool(item))
        elif not isinstance(arg, str) or arg.upper() in ("TRUE", "FALSE"):
            found.append(to_bool(arg))
    if not found:
        raise FormulaError(VALUE)
    return found


@function("AND")
def and_(*args: Value) -> bool:
    return all(_logicals(args))


@function("OR")
def or_(*args: Value) -> bool:
    return any(_logicals(args))


@function("XOR")
def xor(*args: Value) -> bool:
    return sum(_logicals(args)) % 2 == 1


@function("NOT", kind="scalar")
def not_(value: Scalar) -> bool:
    return not to_bool(value)


@function("TRUE")
def true() -> bool:
    return True


@function("FALSE")
def false() -> bool:
    return False


@function("LET", kind="lazy")
def let(engine: "Engine", *args: Node) -> Value:
    if len(args) < 3 or len(args) % 2 == 0:
        raise UncalculableError("LET: wrong number of arguments")
    scope: dict[str, Any] = {}
    engine.scopes.append(scope)
    try:
        for name, value in zip(args[:-1:2], args[1:-1:2], strict=True):
            if not isinstance(name, Name):
                raise UncalculableError("LET: not a name")
            is_lambda = isinstance(value, Call) and value.name == "LAMBDA"
            scope[name.name.casefold()] = (
                lambda_of(engine, value) if is_lambda else engine.eval(value, engine.array_mode)
            )
        return engine.eval(args[-1], engine.array_mode)
    finally:
        engine.scopes.pop()
