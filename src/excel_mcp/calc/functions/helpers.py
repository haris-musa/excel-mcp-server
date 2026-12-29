"""Argument handling shared by the function categories."""

from collections.abc import Iterable, Sequence

from excel_mcp.calc.values import (
    NA,
    NUM,
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    Scalar,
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


def numeric_matrix(value: Value) -> list[list[float]]:
    grid = as_grid(value)
    if not all(is_number(v) for v in grid.flat()):
        raise FormulaError(VALUE)
    return [[float(v) for v in row] for row in grid.rows]  # pyright: ignore[reportArgumentType]


def pairs(xs: Value, ys: Value) -> tuple[list[float], list[float]]:
    """Paired numbers of two equally sized arrays, skipping pairs where either is not a number."""
    first, second = as_grid(xs), as_grid(ys)
    if first.height * first.width != second.height * second.width:
        raise FormulaError(NA)
    left, right = [], []
    for a, b in zip(first.flat(), second.flat(), strict=True):
        for value in (a, b):
            if isinstance(value, ExcelError):
                raise FormulaError(value)
        if is_number(a) and is_number(b):
            left.append(float(a))
            right.append(float(b))
    return left, right
