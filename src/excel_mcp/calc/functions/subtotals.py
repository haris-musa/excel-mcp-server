"""SUBTOTAL and AGGREGATE, which skip hidden rows, nested subtotals and errors."""

import math
from typing import TYPE_CHECKING

from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.worksheet.filters import FilterColumn
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.functions.helpers import flat
from excel_mcp.calc.parser import Call, Literal, Node, Ref, children
from excel_mcp.calc.registry import FUNCTIONS, function
from excel_mcp.calc.values import (
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    RefGrid,
    Scalar,
    UncalculableError,
    Value,
    is_number,
    to_int,
    to_number,
)
from excel_mcp.calc.whole import readable

if TYPE_CHECKING:
    from excel_mcp.calc.engine import Engine

_SUBTOTAL = {
    1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT",
    7: "STDEV.S", 8: "STDEV.P", 9: "SUM", 10: "VAR.S", 11: "VAR.P",
}  # fmt: skip
_AGGREGATE = {**_SUBTOTAL, 12: "MEDIAN", 13: "MODE.SNGL"}
_WITH_K = {14: "LARGE", 15: "SMALL", 16: "PERCENTILE.INC", 17: "QUARTILE.INC"}
_WITH_K |= {18: "PERCENTILE.EXC", 19: "QUARTILE.EXC"}
_NESTED_NAMES = frozenset({"SUBTOTAL", "AGGREGATE"})


def _calls_nested(engine: "Engine", cell: Cell | MergedCell) -> bool:
    """Whether the formula of a cell calls SUBTOTAL or AGGREGATE, rather than only naming one
    in a text."""
    value = cell.value
    formula = str(value.text if isinstance(value, ArrayFormula) else value).upper()
    if not any(name in formula for name in _NESTED_NAMES):
        return False
    try:
        stack = [engine.tree(cell)]
    except UncalculableError:
        return False
    while stack:
        current = stack.pop()
        if isinstance(current, Call) and current.name in _NESTED_NAMES:
            return True
        stack.extend(children(current))
    return False


def _cells(
    engine: "Engine", node: Node, hidden: str, skip_nested: bool, skip_errors: bool
) -> list[Scalar]:
    """The values of a reference, leaving out what the function ignores.

    ``hidden`` is "skip" to leave out hidden rows, "keep" to include them and "manual" to
    leave out only the rows a filter hid, which is all of them on a sheet with an active filter.
    """
    if node == Literal(None):
        raise FormulaError(VALUE)
    if not isinstance(node, Ref):
        raise UncalculableError("SUBTOTAL or AGGREGATE of something other than a reference")
    sheets = engine.sheets_of(node)
    if len(sheets) > 1:
        raise FormulaError(VALUE)
    sheet = sheets[0]
    found: list[Scalar] = []
    top = node.top or 1
    last_row, last_column = engine.extent(sheet)
    bottom = node.bottom or max(last_row, top)
    left = node.left or 1
    right = node.right or max(last_column, left)
    engine.charge((bottom - top + 1) * (right - left + 1))
    for row in range(top, bottom + 1):
        # get() leaves the sheet as it is; indexing would add a dimension for every row.
        dimension = sheet.row_dimensions.get(row)
        is_hidden = dimension is not None and dimension.hidden
        if is_hidden and hidden == "skip":
            continue
        if is_hidden and hidden == "manual" and _filtered(sheet):
            continue
        for col in range(left, right + 1):
            cell = sheet._cells.get((row, col))
            if (
                skip_nested
                and cell is not None
                and cell.data_type == "f"
                and _calls_nested(engine, cell)
            ):
                continue
            value = engine.cell_value(sheet, row, col)
            if skip_errors and isinstance(value, ExcelError):
                continue
            found.append(value)
    return found


def _array(engine: "Engine", node: Node, skip_errors: bool) -> list[Scalar]:
    """The values of a calculated array, where Excel skips no hidden rows or nested subtotals."""
    value = readable("AGGREGATE", engine.eval(node, array=True))
    if isinstance(value, RefGrid) or not isinstance(value, Grid):
        raise UncalculableError("AGGREGATE of something other than a reference or an array")
    return [item for item in flat([value]) if not (skip_errors and isinstance(item, ExcelError))]


def _has_criteria(column: FilterColumn) -> bool:
    return any(
        part is not None
        for part in (
            column.filters,
            column.customFilters,
            column.top10,
            column.dynamicFilter,
            column.colorFilter,
            column.iconFilter,
        )
    )


def _filtered(sheet: Worksheet) -> bool:
    """Whether the sheet has a filter with criteria, which makes every hidden row a filtered one."""
    filters = [sheet.auto_filter, *(table.autoFilter for table in sheet.tables.values())]
    return any(
        _has_criteria(column)
        for found in filters
        if found is not None
        for column in found.filterColumn
    )


def _apply(name: str, values: list[Scalar], extra: tuple[Value, ...] = ()) -> Value:
    if name == "COUNT":
        return float(sum(is_number(v) for v in values))
    if name == "COUNTA":
        return float(sum(v is not None for v in values))
    for value in values:
        if isinstance(value, ExcelError):
            raise FormulaError(value)
    numbers_only = Grid([[v for v in values if is_number(v)]])
    return FUNCTIONS[name].call(numbers_only, *extra)


@function("SUBTOTAL", kind="lazy")
def subtotal(engine: "Engine", function_num: Node, *references: Node) -> Value:
    code = to_int(engine.scalar(function_num))
    if not (1 <= code <= 11 or 101 <= code <= 111):
        raise FormulaError(VALUE)
    ignore_hidden = code > 100
    values: list[Scalar] = []
    for reference in references:
        values += _cells(
            engine,
            reference,
            hidden="skip" if ignore_hidden else "manual",
            skip_nested=True,
            skip_errors=False,
        )
    return _apply(_SUBTOTAL[code % 100], values)


@function("AGGREGATE", kind="lazy")
def aggregate(engine: "Engine", function_num: Node, options: Node, *rest: Node) -> Value:
    code = to_int(engine.scalar(function_num))
    # Excel rounds the option down, so -0.5 is -1 and not valid.
    option = math.floor(round(to_number(engine.scalar(options)), 6))
    if not 0 <= option <= 7 or not 1 <= code <= 19:
        raise FormulaError(VALUE)
    skip_nested = option in (0, 1, 2, 3)
    skip_errors = option in (2, 3, 6, 7)
    hidden = "skip" if option in (1, 3, 5, 7) else "keep"
    if code in _WITH_K:
        if len(rest) != 2:
            raise FormulaError(VALUE)
        if isinstance(rest[0], Ref) or rest[0] == Literal(None):
            values = _cells(engine, rest[0], hidden, skip_nested, skip_errors)
        else:
            values = _array(engine, rest[0], skip_errors)
        k = engine.scalar(rest[1])
        if isinstance(rest[1], Ref) and isinstance(k, ExcelError):
            raise FormulaError(VALUE)
        return _apply(_WITH_K[code], values, (k,))
    if not rest:
        raise FormulaError(VALUE)
    values = [
        value
        for reference in rest
        for value in _cells(engine, reference, hidden, skip_nested, skip_errors)
    ]
    return _apply(_AGGREGATE[code], values)
