"""Functions that build arrays; a cell that is not array-entered shows the first element."""

import math
from typing import TYPE_CHECKING

from excel_mcp.calc.functions.helpers import as_grid
from excel_mcp.calc.functions.lookup import exact_extent
from excel_mcp.calc.parser import Literal, Node, Ref
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import (
    CALC,
    ERROR_NUMBERS,
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    RefGrid,
    Scalar,
    UncalculableError,
    Value,
    check_array_size,
    scalar,
    to_bool,
    to_int,
    to_number,
)

if TYPE_CHECKING:
    from excel_mcp.calc.engine import Engine


@function("ANCHORARRAY", kind="lazy")
def anchor_array(engine: "Engine", reference: Node) -> Value:
    """``A1#``: the whole range the dynamic array formula in A1 spills into."""
    if not isinstance(reference, Ref):
        raise UncalculableError("spill reference to a computed value")
    return engine.anchored(reference)


def anchor_target(engine: "Engine", reference: Node) -> Ref:
    """The range a spill reference stands for."""
    spilled = anchor_array(engine, reference)
    assert isinstance(reference, Ref) and isinstance(spilled, Grid)
    top, left = reference.top, reference.left
    if isinstance(spilled, RefGrid):
        top, left = spilled.top, spilled.left
    assert top is not None and left is not None
    bottom, right = top + spilled.height - 1, left + spilled.width - 1
    return Ref(reference.sheets, top, left, bottom, right, False)


@function("SEQUENCE", kind="lazy")
def sequence(
    engine: "Engine",
    rows: Node,
    columns: Node | None = None,
    start: Node | None = None,
    step: Node | None = None,
) -> Grid:
    # Lazy, so an omitted argument (a None literal) defaults to 1, as in Excel,
    # while a blank cell is still 0: SEQUENCE(,5) is one row, SEQUENCE(A1) with
    # A1 blank is #CALC!. The other arguments go through engine.scalar, keeping
    # implicit intersection of a range with the formula cell. All four are
    # evaluated, then read in order: an error argument is the result, and text
    # that is not a number before it is #VALUE!.
    def argument(node: Node | None) -> Scalar:
        if node is None or (isinstance(node, Literal) and node.value is None):
            return 1
        return engine.scalar(node)

    values = [argument(node) for node in (rows, columns, start, step)]
    height, width = to_int(values[0]), to_int(values[1])
    first, delta = to_number(values[2]), to_number(values[3])
    if height < 0 or width < 0:
        raise FormulaError(VALUE)
    if height == 0 or width == 0:
        raise FormulaError(CALC)
    check_array_size(height, width)
    return Grid([[first + (r * width + c) * delta for c in range(width)] for r in range(height)])


def _sort_key(value: Scalar) -> tuple[int, float | str]:
    """Excel's order: numbers, text, FALSE, TRUE, then errors by their number."""
    if isinstance(value, ExcelError):
        if value.code not in ERROR_NUMBERS:
            raise UncalculableError(f"sorting {value.code}")
        return (3, ERROR_NUMBERS[value.code])
    if isinstance(value, bool):
        return (2, value)
    if isinstance(value, str):
        return (1, value.casefold())
    return (0, float(value))  # pyright: ignore[reportArgumentType]


def _sorted_lines(lines: list[list[Value]], keys: list[tuple[list[Scalar], bool]]) -> list[int]:
    """The line order for sorting by each key, the last key first so that ties keep the order
    the earlier keys gave them. Blank cells come last whichever way the key sorts."""
    order = list(range(len(lines)))
    for column, descending in reversed(keys):
        filled = [i for i in order if column[i] is not None]
        filled.sort(key=lambda i, c=column: _sort_key(c[i]), reverse=descending)
        order = filled + [i for i in order if column[i] is None]
    return order


def _take_lines(grid: Grid, order: list[int], by_column: bool) -> Grid:
    if by_column:
        return Grid([[line[i] for i in order] for line in grid.rows])
    return Grid([list(grid.rows[i]) for i in order])


@function("SORT", array=(0,))
def sort(
    array: Value, sort_index: Value = 1, sort_order: Value = 1, by_column: Value = False
) -> Grid:
    grid = exact_extent(array)
    columns = to_bool(scalar(by_column))
    lines = grid.columns() if columns else grid.rows
    # An omitted index or order (a None literal, unlike a blank cell) defaults
    # to 1, as in Excel: SORT(A1:A3,,-1) sorts the first column descending.
    index = 1 if sort_index is None else to_int(scalar(sort_index))
    if not 1 <= index <= (grid.height if columns else grid.width):
        raise FormulaError(VALUE)
    direction = 1 if sort_order is None else math.floor(to_number(scalar(sort_order)))
    if direction not in (1, -1):
        raise FormulaError(VALUE)
    descending = direction == -1
    key = grid.rows[index - 1] if columns else [line[index - 1] for line in grid.rows]
    order = _sorted_lines(lines, [(key, descending)])  # pyright: ignore[reportArgumentType]
    return _take_lines(grid, order, columns)


@function("SORTBY", array=True, omitted={0: 0})
def sortby(array: Value, *keys: Value) -> Grid:
    grid = exact_extent(array)
    lines = [exact_extent(key) for key in keys[::2]]
    by_column = all((line.height, line.width) == (1, grid.width) for line in lines)
    if not by_column and any((line.height, line.width) != (grid.height, 1) for line in lines):
        raise FormulaError(VALUE)
    specs: list[tuple[list[Scalar], bool]] = []
    for position, line in zip(range(0, len(keys), 2), lines, strict=True):
        # An omitted order (absent, or a None literal between commas) defaults
        # to ascending, as in SORT; a blank cell is still 0 and rejected below.
        given = keys[position + 1] if position + 1 < len(keys) else None
        order = 1 if given is None else math.floor(to_number(scalar(given)))
        if order not in (1, -1):
            raise FormulaError(VALUE)
        specs.append((line.flat(), order == -1))  # pyright: ignore[reportArgumentType]
    sorted_ = grid.columns() if by_column else grid.rows
    return _take_lines(grid, _sorted_lines(sorted_, specs), by_column)  # pyright: ignore[reportArgumentType]


def _identity(value: Scalar) -> tuple[object, ...]:
    if isinstance(value, str):
        return ("s", value.casefold())
    return (type(value).__name__ if isinstance(value, bool) else "n", value)


@function("UNIQUE", array=(0,))
def unique(array: Value, by_column: Value = False, exactly_once: Value = False) -> Grid:
    grid = exact_extent(array)
    columns = to_bool(scalar(by_column))
    lines = grid.columns() if columns else [list(line) for line in grid.rows]
    seen: dict[tuple[object, ...], int] = {}
    for line in lines:
        key = tuple(_identity(v) for v in line)  # pyright: ignore[reportArgumentType]
        seen[key] = seen.get(key, 0) + 1
    chosen, done = [], set()
    for line in lines:
        key = tuple(_identity(v) for v in line)  # pyright: ignore[reportArgumentType]
        if key in done or (to_bool(scalar(exactly_once)) and seen[key] > 1):
            continue
        done.add(key)
        chosen.append(line)
    if not chosen:
        raise FormulaError(CALC)
    return Grid([list(c) for c in zip(*chosen, strict=True)]) if columns else Grid(chosen)


@function("FILTER", kind="raw", array=(0, 1), omitted={0: VALUE, 1: VALUE, 2: ...})
def filter_(array: Value, include: Value, if_empty: Value = ...) -> Value:  # pyright: ignore[reportArgumentType]
    for argument in (array, include):
        if isinstance(argument, ExcelError):
            raise FormulaError(argument)
    grid, flags = exact_extent(array), exact_extent(include)
    if flags.width == 1 and flags.height == grid.height:
        keep = [i for i, row in enumerate(flags.rows) if _flag(row[0])]
        result = Grid([list(grid.rows[i]) for i in keep]) if keep else None
    elif flags.height == 1 and flags.width == grid.width:
        keep = [i for i, flag in enumerate(flags.rows[0]) if _flag(flag)]
        result = Grid([[line[i] for i in keep] for line in grid.rows]) if keep else None
    else:
        raise FormulaError(VALUE)
    if result is not None:
        return result
    if if_empty is ...:
        raise FormulaError(CALC)
    return if_empty


def _flag(value: Value) -> bool:
    flag = scalar(value)
    if isinstance(flag, ExcelError):
        raise FormulaError(flag)
    if isinstance(flag, str):
        raise FormulaError(VALUE)
    return bool(flag)


def _positions(indexes: tuple[Value, ...], size: int) -> list[int]:
    chosen = []
    for item in indexes:
        n = to_int(scalar(item))
        if n == 0 or abs(n) > size:
            raise FormulaError(VALUE)
        chosen.append(n - 1 if n > 0 else size + n)
    return chosen


@function("CHOOSEROWS", array=(0,), omitted={0: VALUE})
def chooserows(array: Value, *indexes: Value) -> Grid:
    grid = exact_extent(array)
    rows = _positions(indexes, grid.height)
    check_array_size(len(rows), grid.width)
    return Grid([list(grid.rows[i]) for i in rows])


@function("CHOOSECOLS", array=(0,), omitted={0: VALUE})
def choosecols(array: Value, *indexes: Value) -> Grid:
    grid = exact_extent(array)
    columns = _positions(indexes, grid.width)
    check_array_size(grid.height, len(columns))
    return Grid([[line[i] for i in columns] for line in grid.rows])


def _count(count: Value) -> int | None:
    return None if count is None else to_int(scalar(count))


def _slice(size: int, n: int | None, drop: bool) -> slice:
    if n is None:
        return slice(None)
    if drop:
        return slice(n, None) if n >= 0 else slice(None, max(size + n, 0))
    if abs(n) >= size:
        return slice(None)
    return slice(None, n) if n >= 0 else slice(size + n, None)


@function("TAKE", array=(0,), omitted={0: VALUE})
def take(array: Value, rows: Value, columns: Value = None) -> Grid:
    grid = exact_extent(array)
    counts = _count(rows), _count(columns)  # both read first: a text count is #VALUE!
    if 0 in counts:
        raise FormulaError(CALC)
    return Grid(_kept(grid, counts, drop=False))


@function("DROP", array=(0,), omitted={0: VALUE})
def drop(array: Value, rows: Value, columns: Value = None) -> Grid:
    kept = _kept(exact_extent(array), (_count(rows), _count(columns)), drop=True)
    if not kept or not kept[0]:
        raise FormulaError(CALC)
    return Grid(kept)


def _kept(grid: Grid, counts: tuple[int | None, int | None], drop: bool) -> list[list[Scalar]]:
    rows, columns = counts
    kept = grid.rows[_slice(grid.height, rows, drop)]
    return [list(line[_slice(grid.width, columns, drop)]) for line in kept]


@function("VSTACK", array=True, omitted=dict.fromkeys(range(255), VALUE))
def vstack(*arrays: Value) -> Grid:
    grids = [as_grid(a) for a in arrays]
    width = max(g.width for g in grids)
    check_array_size(sum(g.height for g in grids), width)
    pad: Scalar = ExcelError("#N/A")
    return Grid([list(line) + [pad] * (width - g.width) for g in grids for line in g.rows])


@function("HSTACK", array=True, omitted=dict.fromkeys(range(255), VALUE))
def hstack(*arrays: Value) -> Grid:
    grids = [as_grid(a) for a in arrays]
    height = max(g.height for g in grids)
    check_array_size(height, sum(g.width for g in grids))
    pad: Scalar = ExcelError("#N/A")
    return Grid(
        [
            [v for g in grids for v in (g.rows[r] if r < g.height else [pad] * g.width)]
            for r in range(height)
        ]
    )
