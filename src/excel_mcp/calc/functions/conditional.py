"""Conditional aggregates: COUNTIF, SUMIFS, AVERAGEIF and friends."""

from collections.abc import Callable
from typing import TYPE_CHECKING

from excel_mcp.calc.criteria import criterion
from excel_mcp.calc.functions.helpers import selected_numbers
from excel_mcp.calc.functions.math import naive_sum
from excel_mcp.calc.functions.statistical import mean
from excel_mcp.calc.parser import Node, Ref
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import (
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    RefGrid,
    Scalar,
    UncalculableError,
    Value,
    scalar,
    single_cell,
)

if TYPE_CHECKING:
    from excel_mcp.calc.engine import Engine


def _reference(value: Value) -> RefGrid:
    if isinstance(value, ExcelError):
        raise FormulaError(value)
    if not isinstance(value, RefGrid):
        raise FormulaError(VALUE)
    return value


def _matches(conditions: tuple[Value, ...], *totals: Value) -> list[tuple[int, int]]:
    """Positions where every (range, criterion) pair of ``conditions`` holds. ``totals`` are
    ranges that need the same shape."""
    selected = [_reference(total) for total in totals]
    ranges = [_reference(conditions[i]) for i in range(0, len(conditions), 2)]
    tests = [criterion(scalar(conditions[i])) for i in range(1, len(conditions), 2)]
    first = ranges[0]
    if any(r.height != first.height or r.width != first.width for r in [*selected, *ranges]):
        raise FormulaError(VALUE)
    return [
        (row, col)
        for row in range(first.height)
        for col in range(first.width)
        if all(test(r.rows[row][col]) for r, test in zip(ranges, tests, strict=True))  # pyright: ignore[reportArgumentType]
    ]


def _selected(name: str, total: Value, conditions: tuple[Value, ...]) -> list[float]:
    if len(conditions) % 2 or not conditions:
        raise UncalculableError(f"{name}: wrong number of arguments")
    positions = _matches(conditions, total)
    cells = _reference(total)
    return selected_numbers([cells.rows[row][col] for row, col in positions])


@function("COUNTIF", kind="raw")
def countif(cells: Value, crit: Value) -> float:
    return float(len(_matches((cells, crit))))


@function("COUNTIFS", kind="raw")
def countifs(*conditions: Value) -> float:
    if len(conditions) % 2:
        raise UncalculableError("COUNTIFS: wrong number of arguments")
    return float(len(_matches(conditions)))


@function("SUMIFS", kind="raw")
def sumifs(total: Value, *conditions: Value) -> float:
    return naive_sum(_selected("SUMIFS", total, conditions))


@function("AVERAGEIFS", kind="raw")
def averageifs(total: Value, *conditions: Value) -> float:
    return mean(_selected("AVERAGEIFS", total, conditions))


@function("MINIFS", kind="raw")
def minifs(total: Value, *conditions: Value) -> float:
    return min(_selected("MINIFS", total, conditions), default=0.0)


@function("MAXIFS", kind="raw")
def maxifs(total: Value, *conditions: Value) -> float:
    return max(_selected("MAXIFS", total, conditions), default=0.0)


def _resized(engine: "Engine", node: Node | None, cells: RefGrid) -> RefGrid:
    """The range ``node`` names, resized to ``cells``' shape from its top-left cell (SUMIF)."""
    if node is None:
        return cells
    if not isinstance(node, Ref) or node.top is None or node.left is None:
        shown = _reference(engine.eval(node))
        if shown.height == cells.height and shown.width == cells.width:
            return shown
        raise UncalculableError("SUMIF with a computed sum range of a different size")
    resized = Ref(
        node.sheets,
        node.top,
        node.left,
        node.top + cells.height - 1,
        node.left + cells.width - 1,
        node.relative,
    )
    return engine.reference(resized)


def _conditional(
    engine: "Engine",
    cells: Node,
    crit: Node,
    total: Node | None,
    combine: Callable[[list[float]], float],
) -> Value:
    source = _reference(engine.eval(cells))
    criteria = single_cell(engine.operand(crit, engine.array_mode))
    target = _resized(engine, total, source)

    def result(value: Scalar) -> float:
        test = criterion(value)
        found = [
            target.rows[row][col]
            for row in range(source.height)
            for col in range(source.width)
            if test(source.rows[row][col])  # pyright: ignore[reportArgumentType]
        ]
        return combine(selected_numbers(found))

    if engine.array_mode and isinstance(criteria, Grid):
        return engine.lift(result, criteria, source, target)
    return result(scalar(criteria))


@function("SUMIF", kind="lazy")
def sumif(engine: "Engine", cells: Node, crit: Node, total: Node | None = None) -> Value:
    return _conditional(engine, cells, crit, total, naive_sum)


@function("AVERAGEIF", kind="lazy")
def averageif(engine: "Engine", cells: Node, crit: Node, total: Node | None = None) -> Value:
    return _conditional(engine, cells, crit, total, mean)
