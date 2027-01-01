"""Lookup and reference functions."""

from typing import TYPE_CHECKING

from excel_mcp.calc.functions import search
from excel_mcp.calc.parser import Literal, Node, Ref
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import (
    NA,
    REF,
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    RefGrid,
    Scalar,
    UncalculableError,
    Value,
    scalar,
    to_bool,
    to_int,
    to_number,
)
from excel_mcp.calc.whole import WholeArray
from excel_mcp.refs import MAX_COLUMN, MAX_ROW

if TYPE_CHECKING:
    from excel_mcp.calc.engine import Engine


def exact_extent(grid: Value, *, rows: bool = True, cols: bool = True) -> Grid:
    """A grid whose size, in the dimensions asked for, is that of the range it came from."""
    if not isinstance(grid, Grid):
        return Grid([[grid]])
    if (rows and grid.clipped_rows) or (cols and grid.clipped_cols):
        raise UncalculableError("whole row or column reference where its size matters")
    return grid


def vector(value: Value) -> search.Line:
    grid = value if isinstance(value, Grid) else Grid([[value]])
    if grid.total_rows != 1 and grid.total_cols != 1:
        raise FormulaError(NA)
    return _first_line(grid, across=grid.total_rows == 1)


def _first_line(grid: Grid, *, across: bool) -> search.Line:
    """The first row of a grid, or its first column."""
    if across:
        after = grid.beyond(0, grid.width) if grid.clipped_cols else None
        return search.Line(grid.rows[0], after, grid.total_cols)
    after = grid.beyond(grid.height, 0) if grid.clipped_rows else None
    return search.Line([row[0] for row in grid.rows], after, grid.total_rows)


def _at(table: Grid, row: int, col: int) -> Scalar:
    value = table.at(row, col)
    return 0.0 if value is None else value


def _table_lookup(
    lookup: Scalar, table: Grid, index: Scalar, approximate: Scalar, by_row: bool
) -> Scalar:
    position = to_int(index)
    if position < 1:
        raise FormulaError(VALUE)
    if position > (table.height if by_row else table.width):
        raise FormulaError(REF)
    line = _first_line(table, across=by_row)
    key = search.lookup_key(lookup)
    if to_bool(approximate):
        found = search.last_not_above(key, line.bisected_for(key))
    else:
        found = search.exact(key, line.first_of_each(), wildcards=True)
    if found is None:
        raise FormulaError(NA)
    return _at(table, position - 1, found) if by_row else _at(table, found, position - 1)


@function("VLOOKUP", omitted={1: NA})
def vlookup(lookup: Value, table: Value, column: Value, approximate: Value = True) -> Scalar:
    return _table_lookup(
        scalar(lookup),
        exact_extent(table, rows=False),
        scalar(column),
        scalar(approximate),
        by_row=False,
    )


@function("HLOOKUP", omitted={1: NA})
def hlookup(lookup: Value, table: Value, row: Value, approximate: Value = True) -> Scalar:
    return _table_lookup(
        scalar(lookup),
        exact_extent(table, cols=False),
        scalar(row),
        scalar(approximate),
        by_row=True,
    )


@function("MATCH")
def match(lookup: Value, array: Value, kind: Value = 1) -> float:
    order = to_number(scalar(kind))
    key = search.lookup_key(scalar(lookup))
    if not isinstance(array, Grid):
        # Excel refuses a value typed in, but not an array of one, which is no longer told apart.
        raise UncalculableError("MATCH in a single value")
    line = vector(array)
    if order > 0:
        found = search.last_not_above(key, line.bisected_for(key))
    elif order < 0:
        found = search.first_not_below(key, line.bisected_for(key))
    else:
        found = search.exact(key, line.first_of_each(), wildcards=True)
    if found is None:
        raise FormulaError(NA)
    return float(found + 1)


@function("INDEX", array=(0,), omitted={0: VALUE})
def index(array: Value, row: Value = None, column: Value = ...) -> Value:  # pyright: ignore[reportArgumentType]
    grid = array if isinstance(array, Grid) else Grid([[array]])
    r, c = to_int(scalar(row)), 0 if column is ... else to_int(scalar(column))
    if column is ... and grid.total_rows > 1 and grid.total_cols > 1:
        raise FormulaError(REF)
    if column is ... and grid.total_rows == 1:
        r, c = 0, r
    if r < 0 or c < 0:
        raise FormulaError(VALUE)
    reference = grid if isinstance(grid, RefGrid) else None
    if r > grid.total_rows or c > grid.total_cols:
        raise FormulaError(REF)
    if isinstance(grid, WholeArray) and not (r if grid.clipped_rows else c):
        if (c if grid.clipped_rows else r) and len(grid.edge) > 1:
            raise UncalculableError("a line of an array of whole rows or columns")
        return grid
    lines = range(grid.height) if r == 0 else [r - 1]
    places = range(grid.width) if c == 0 else [c - 1]
    picked: list[list[Value]] = [[grid.at(i, j) for j in places] for i in lines]
    if reference:
        top = reference.top + max(r - 1, 0)
        left = reference.left + max(c - 1, 0)
        return RefGrid(
            picked,
            top,
            left,
            reference.sheets,
            clipped_rows=reference.clipped_rows and r == 0,
            clipped_cols=reference.clipped_cols and c == 0,
            sheet=reference.sheet,
        )
    if len(picked) == 1 and len(picked[0]) == 1:
        return picked[0][0]
    return Grid(picked)


def _x_position(lookup: Scalar, line: search.Line, match_mode: int, search_mode: int) -> int | None:
    if match_mode not in (-1, 0, 1, 2) or search_mode not in (1, -1, 2, -2):
        raise FormulaError(VALUE)
    if abs(search_mode) == 2:
        if match_mode == 2:
            raise FormulaError(VALUE)
        return search.bisect(lookup, line, nearest=match_mode, descending=search_mode == -2)
    reverse = search_mode == -1
    values = line.first_of_each()
    if match_mode in (0, 2):
        found = search.exact(
            lookup, values, wildcards=match_mode == 2, from_end=reverse, blank_matches=True
        )
    else:
        found = search.nearest(lookup, values, match_mode, from_end=reverse)
    return len(line) - 1 if reverse and found == len(line.held) else found


@function("XMATCH", array=(1,), omitted={1: VALUE, 3: 1})
def xmatch(lookup: Value, array: Value, match_mode: Value = 0, search_mode: Value = 1) -> float:
    found = _x_position(
        scalar(lookup),
        vector(array),
        to_int(scalar(match_mode)),
        to_int(scalar(search_mode)),
    )
    if found is None:
        raise FormulaError(NA)
    return float(found + 1)


@function("XLOOKUP", kind="raw", array=(1, 2), omitted={5: 1})
def xlookup(
    lookup: Value,
    lookup_array: Value,
    return_array: Value,
    if_not_found: Value = ...,  # pyright: ignore[reportArgumentType]
    match_mode: Value = 0,
    search_mode: Value = 1,
) -> Value:
    for argument in (lookup, lookup_array, return_array):
        if isinstance(argument, ExcelError):
            raise FormulaError(argument)
    line = vector(lookup_array)
    by_row = isinstance(lookup_array, Grid) and lookup_array.total_rows == 1 < len(line)
    results = exact_extent(return_array, rows=by_row, cols=not by_row)
    if (results.total_cols if by_row else results.total_rows) != len(line):
        raise FormulaError(VALUE)
    found = _x_position(
        scalar(lookup), line, to_int(scalar(match_mode)), to_int(scalar(search_mode))
    )
    if found is None:
        if if_not_found is ... or if_not_found is None:
            raise FormulaError(NA)
        return if_not_found
    if by_row:
        rows = [[results.at(row, found)] for row in range(results.height)]
    else:
        rows = [[results.at(found, col) for col in range(results.width)]]
    searched_for_an_array = isinstance(lookup, Grid) and not isinstance(lookup, RefGrid)
    if isinstance(results, RefGrid) and not searched_for_an_array:
        top, left = results.top, results.left
        top, left = (top, left + found) if by_row else (top + found, left)
        return RefGrid(rows, top, left, 1, sheet=results.sheet)  # pyright: ignore[reportArgumentType]
    return rows[0][0] if len(rows) == len(rows[0]) == 1 else Grid(rows)


@function("ROWS", array=(0,))
def rows(array: Value) -> float:
    grid = array if isinstance(array, Grid) else Grid([[array]])
    return float(grid.total_rows)


@function("COLUMNS", array=(0,))
def columns(array: Value) -> float:
    grid = array if isinstance(array, Grid) else Grid([[array]])
    return float(grid.total_cols)


@function("LOOKUP", array=(1, 2), omitted={1: VALUE, 2: VALUE})
def lookup(value: Value, lookup_array: Value, result_vector: Value = None) -> Scalar:
    key = scalar(value)
    if isinstance(key, ExcelError):
        raise FormulaError(key)
    keys = lookup_array if isinstance(lookup_array, Grid) else Grid([[lookup_array]])
    # A wide array is searched in its first row, any other in its first column. Without a result
    # vector, its last row or column holds the results.
    wide = keys.total_cols > keys.total_rows
    searched = search.lookup_key(key)
    found = search.last_not_above(searched, _first_line(keys, across=wide).bisected_for(searched))
    if found is None:
        raise FormulaError(NA)
    if result_vector is None:
        return keys.at(keys.height - 1, found) if wide else keys.at(found, keys.width - 1)
    results = vector(result_vector)
    if found >= len(results):
        if isinstance(result_vector, RefGrid):
            raise UncalculableError("LOOKUP result past the end of its range")
        raise FormulaError(NA)
    return results[found]


def offset_target(
    engine: "Engine",
    reference: Node,
    rows: Node,
    columns: Node,
    height: Node | None = None,
    width: Node | None = None,
) -> Ref:
    """The range OFFSET moves to. A negative height or width counts up or to the left."""
    if not (
        isinstance(reference, Ref)
        and reference.top
        and reference.left
        and reference.bottom
        and reference.right
    ):
        raise UncalculableError("OFFSET from a name or a whole row or column")
    shift_rows, shift_cols = to_int(engine.scalar(rows)), to_int(engine.scalar(columns))
    tall = (
        reference.bottom - reference.top + 1
        if height is None or height == Literal(None)
        else to_int(engine.scalar(height))
    )
    wide = (
        reference.right - reference.left + 1
        if width is None or width == Literal(None)
        else to_int(engine.scalar(width))
    )
    top, left = reference.top + shift_rows, reference.left + shift_cols
    if tall < 0:
        top, tall = top + tall + 1, -tall
    if wide < 0:
        left, wide = left + wide + 1, -wide
    if not tall or not wide or top < 1 or left < 1:
        raise FormulaError(REF)
    if top + tall - 1 > MAX_ROW or left + wide - 1 > MAX_COLUMN:
        raise FormulaError(REF)
    return Ref(reference.sheets, top, left, top + tall - 1, left + wide - 1, False)


@function("OFFSET", kind="lazy")
def offset(
    engine: "Engine",
    reference: Node,
    rows: Node,
    columns: Node,
    height: Node | None = None,
    width: Node | None = None,
) -> Value:
    return engine.reference(offset_target(engine, reference, rows, columns, height, width))
