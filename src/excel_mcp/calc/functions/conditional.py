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
    if not isinstance(value, RefGrid) or value.sheets > 1:
        raise FormulaError(VALUE)
    return value


def _matches(conditions: tuple[Value, ...], *totals: Value) -> tuple[list[tuple[int, int]], int]:
    """Matching positions and the number of matching blanks beyond the used range."""
    selected = [_reference(total) for total in totals]
    ranges = [_reference(conditions[i]) for i in range(0, len(conditions), 2)]
    tests = [criterion(scalar(conditions[i])) for i in range(1, len(conditions), 2)]
    first = ranges[0]
    for other in [*selected, *ranges]:
        if other.total_rows != first.total_rows or other.total_cols != first.total_cols:
            raise FormulaError(VALUE)
        if other.height != first.height or other.width != first.width:
            raise UncalculableError("whole rows or columns with different used ranges")
    positions = [
        (row, col)
        for row in range(first.height)
        for col in range(first.width)
        if all(test(r.rows[row][col]) for r, test in zip(ranges, tests, strict=True))  # pyright: ignore[reportArgumentType]
    ]
    blanks = first.total_rows * first.total_cols - first.height * first.width
    return positions, blanks if blanks and all(test(None) for test in tests) else 0


def _selected(name: str, total: Value, conditions: tuple[Value, ...]) -> list[float]:
    if len(conditions) % 2 or not conditions:
        raise UncalculableError(f"{name}: wrong number of arguments")
    positions, _ = _matches(conditions, total)
    cells = _reference(total)
    return selected_numbers([cells.rows[row][col] for row, col in positions])


@function("COUNTIF", kind="raw")
def countif(cells: Value, crit: Value) -> float:
    return countifs(cells, crit)


@function("COUNTIFS", kind="raw")
def countifs(*conditions: Value) -> float:
    if len(conditions) % 2:
        raise UncalculableError("COUNTIFS: wrong number of arguments")
    positions, blanks = _matches(conditions)
    return float(len(positions) + blanks)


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
        if shown.total_rows == cells.total_rows and shown.total_cols == cells.total_cols:
            return shown
        raise UncalculableError("SUMIF with a computed sum range of a different size")
    bottom, right = node.top + cells.height - 1, node.left + cells.width - 1
    if cells.clipped:
        # A criterion that blank cells meet selects what lies beside the unused ones too.
        last_row, last_column = engine.extent(engine.sheets_of(node)[0])
        bottom = max(bottom, last_row) if cells.clipped_rows else bottom
        right = max(right, last_column) if cells.clipped_cols else right
    resized = Ref(
        node.sheets,
        node.top,
        node.left,
        bottom,
        right,
        node.relative,
    )
    return _reference(engine.reference(resized))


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
            value
            for row, line in enumerate(target.rows)
            for col, value in enumerate(line)
            if test(source.at(row, col))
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
