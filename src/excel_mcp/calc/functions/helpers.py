"""Argument handling shared by the function categories."""

from collections.abc import Iterable, Sequence

from excel_mcp.calc.functions.lookup import exact_extent
from excel_mcp.calc.values import (
    NA,
    NUM,
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    Scalar,
    UncalculableError,
    Value,
    is_number,
    to_number,
)


class Omitted:
    """The default of an optional argument, to tell it from a blank cell given for it."""


OMITTED = Omitted()


def require(condition: bool) -> None:
    if not condition:
        raise FormulaError(NUM)


def numbers(args: Iterable[Value]) -> list[float]:
    """Numbers as SUM reads them: text and booleans in ranges are skipped, typed-in ones count."""
    found: list[float] = []
    for arg in args:
        if isinstance(arg, Grid):
            for value in arg.flat():
                if isinstance(value, ExcelError):
                    raise FormulaError(value)
                if is_number(value):
                    found.append(float(value))
        else:
            found.append(to_number(arg))
    return found


def array_numbers(array: Value) -> list[float]:
    """Numbers of an array argument; text, booleans and blanks are skipped."""
    return selected_numbers(array.flat() if isinstance(array, Grid) else [array])


def selected_numbers(values: Sequence[Value]) -> list[float]:
    for value in values:
        if isinstance(value, ExcelError):
            raise FormulaError(value)
    return [float(v) for v in values if is_number(v)]


def flat(args: Iterable[Value]) -> list[Scalar]:
    values: list[Scalar] = []
    for arg in args:
        values.extend(arg.flat() if isinstance(arg, Grid) else [arg])  # pyright: ignore[reportArgumentType]
    return values


def as_grid(value: Value) -> Grid:
    return value if isinstance(value, Grid) else Grid([[value]])


def aligned(first: Value, second: Value) -> tuple[list[Value], list[Value]]:
    """The values of two arrays of one size; whole columns are read down to the same row."""
    grids = as_grid(first), as_grid(second)
    sizes = {(grid.total_rows, grid.total_cols) for grid in grids}
    if len(sizes) > 1 and any(grid.clipped for grid in grids):
        raise UncalculableError("whole rows or columns paired with another shape")
    height, width = max(g.height for g in grids), max(g.width for g in grids)
    left, right = (
        [grid.at(row, col) for row in range(height) for col in range(width)]
        if grid.clipped
        else grid.flat()
        for grid in grids
    )
    return left, right  # pyright: ignore[reportReturnType]


def numeric_matrix(value: Value) -> list[list[float]]:
    grid = exact_extent(value)
    if not all(is_number(v) for v in grid.flat()):
        raise FormulaError(VALUE)
    return [[float(v) for v in row] for row in grid.rows]  # pyright: ignore[reportArgumentType]


def pairs(xs: Value, ys: Value) -> tuple[list[float], list[float]]:
    """Paired numbers of two equally sized arrays, skipping pairs where either is not a number."""
    first, second = as_grid(xs), as_grid(ys)
    if first.total_rows * first.total_cols != second.total_rows * second.total_cols:
        raise FormulaError(NA)
    left, right = [], []
    for a, b in zip(*aligned(first, second), strict=True):
        for value in (a, b):
            if isinstance(value, ExcelError):
                raise FormulaError(value)
        if is_number(a) and is_number(b):
            left.append(float(a))
            right.append(float(b))
    return left, right
