"""Evaluates formulas against the cells of a workbook, the way Excel would.

Anything that cannot be reproduced exactly raises `UncalculableError`; the engine never guesses.
Formulas are evaluated as Excel evaluates ordinary (not array-entered) formulas: a range
where a single value is expected is reduced to the formula cell's own row or column.
"""

import logging
import math
from collections.abc import Callable
from dataclasses import dataclass, replace
from functools import lru_cache
from typing import Any

from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc import functions as functions
from excel_mcp.calc.cells import CellKey, constant
from excel_mcp.calc.costs import cells, text_length
from excel_mcp.calc.dateparts import date_system
from excel_mcp.calc.dynamic import SINGLE_VALUES
from excel_mcp.calc.functions.lambdas import Lambda, run
from excel_mcp.calc.operators import (
    apply_binary,
    apply_percent,
    apply_unary,
    elementwise,
    snap,
)
from excel_mcp.calc.parser import (
    ArrayLiteral,
    Binary,
    Call,
    ErrorLiteral,
    Literal,
    Name,
    Node,
    Percent,
    Ref,
    Unary,
    left_chain,
    parse,
    size,
)
from excel_mcp.calc.registry import FUNCTIONS, Function
from excel_mcp.calc.scheduler import MAX_NAME_DEPTH, Scheduler, TooDeepError
from excel_mcp.calc.specfun import terms
from excel_mcp.calc.tablerefs import bind
from excel_mcp.calc.values import (
    CALC,
    ERRORS,
    NAME,
    NULL,
    NUM,
    REF,
    VALUE,
    ExcelError,
    FormulaError,
    Grid,
    RefGrid,
    Scalar,
    UncalculableError,
    Value,
    legacy_item,
    scalar,
)
from excel_mcp.calc.whole import readable
from excel_mcp.errors import InvalidArgumentError
from excel_mcp.lazy_source import array_ranges
from excel_mcp.lazy_workbook import LazyCells, cell_count, extent
from excel_mcp.refs import CellRange, parse_range
from excel_mcp.workspace import worksheets
from excel_mcp.xlfn import FUTURE_FUNCTIONS

logger = logging.getLogger(__name__)

MAX_WORK = 4_000_000  # units of about a microsecond: cells read, built or walked, steps
TEXT_PER_UNIT = 16
TERMS_PER_UNIT = 8  # terms of the distributions' series and fractions
ARRAYS_PER_UNIT = 8  # ranges of array formulas a cell is looked up in
MAX_DEPTH = 30

# Not calculated for each value of an array. Whether the first three take one value or each of them
# depends on how a formula was entered, and the work of IRR is not known before it runs.
_NOT_FOR_EACH = frozenset(["INDEX", "VLOOKUP", "HLOOKUP", "IRR"])
# Excel gives errors for some arrays of match types and orders, so only the first argument is.
_FIRST_FOR_EACH = frozenset(["MATCH", "RANK", "RANK.AVG", "RANK.EQ"])


@dataclass
class Position:
    sheet: Worksheet
    row: int
    col: int
    array: bool = False  # whether the formula there is an array formula
    area: CellRange | None = None  # the cells a legacy array formula was entered in


class Engine:
    """Calculates formula cells of ``formulas``; ``cached`` holds Excel's stored results."""

    def __init__(
        self,
        cached: Workbook,
        formulas: Workbook,
        filename: str | None = None,
        max_work: int | None = None,
    ) -> None:
        self.workbook = formulas
        self.epoch = formulas.epoch
        self.max_work = max_work or MAX_WORK
        self.filename = filename
        self.sheets = {ws.title.casefold(): ws for ws in worksheets(formulas)}
        self.cached_sheets = {ws.title.casefold(): ws for ws in worksheets(cached)}
        self.cached_by_sheet = {
            ws.title: self.cached_sheets.get(ws.title.casefold()) for ws in self.sheets.values()
        }
        if not self.sheets:
            raise InvalidArgumentError("The workbook has no worksheets.")
        self.stale: set[CellKey] = set()  # cells whose stored results no longer hold
        self.memo: dict[CellKey, Scalar | UncalculableError] = {}
        self.trees: dict[CellKey, Node] = {}
        self.names: dict[tuple[str, str, str, int, int], tuple[Node, int]] = {}
        self.spills: dict[CellKey, Grid] = {}
        self.areas: dict[CellKey, CellRange] = {}  # of legacy array formulas over several cells
        self.unknown: set[CellKey] = set()  # cells array formulas fill with results not known
        self.uncalculated: dict[str, list[CellRange]] = {}  # see `arrays_without_results`
        self.extents: dict[str, tuple[int, tuple[int, int]]] = {}
        self.active: set[CellKey] = set()
        self.work = 0
        self.depth = 0
        self.name_depth = 0
        self.array_mode = False  # whether the lazy function being called is in an array context
        self.scopes: list[dict[str, Any]] = []
        self.here = Position(next(iter(self.sheets.values())), 1, 1)
        self.scheduler = Scheduler(self)

    # -- cells -----------------------------------------------------------------------------

    def calculate(self, sheet: Worksheet, row: int, col: int) -> Scalar:
        """The value of a cell, calculating its formula if Excel stored no result."""
        with date_system(self.epoch):
            return self.scheduler.calculate(sheet, row, col)

    def sheets_in(self, ref: Ref, home: Worksheet) -> list[Worksheet]:
        """The sheets a reference names, read as if the formula sat on ``home``."""
        saved = self.here
        self.here = Position(home, saved.row, saved.col)
        try:
            return self.sheets_of(ref)
        except FormulaError:
            return []
        finally:
            self.here = saved

    def tree(self, cell: Any) -> Node:
        key = (cell.parent.title, cell.row, cell.column)
        if key not in self.trees:
            value = cell.value
            tree = parse(str(value.text if isinstance(value, ArrayFormula) else value))
            self.trees[key] = bind(tree, self.workbook, cell.parent, cell.row, cell.column)
        return self.trees[key]

    def cell_value(self, sheet: Worksheet, row: int, col: int) -> Scalar:
        cell = sheet._cells.get((row, col))
        if cell is None or cell.data_type != "f":
            value = None if cell is None else constant(cell)
            if value is None:
                return self.array_item(sheet, row, col)
            return self.sized(value) if isinstance(value, str) else value
        key = (sheet.title, row, col)
        if key in self.memo:
            remembered = self.memo[key]
            if isinstance(remembered, UncalculableError):
                raise remembered
            return remembered
        stored = self.cached_value(sheet, row, col)
        if stored is not None:
            self.memo[key] = stored
            return stored
        if key in self.active:
            raise UncalculableError("circular reference")
        if self.depth >= MAX_DEPTH:
            raise TooDeepError(sheet, row, col)
        self.charge(1)
        outer, outer_scopes = self.here, self.scopes
        self.here, self.scopes = Position(sheet, row, col), []
        self.active.add(key)
        self.depth += 1
        try:
            result = self.evaluate_cell(cell)
        except UncalculableError as error:
            self.memo[key] = error
            raise
        finally:
            self.depth -= 1
            self.active.discard(key)
            self.here, self.scopes = outer, outer_scopes
        self.memo[key] = result
        return result

    def array_item(self, sheet: Worksheet, row: int, col: int) -> Scalar:
        """The value of an empty cell: what a legacy array formula without stored results gives
        it, or None."""
        if (sheet.title, row, col) in self.unknown:
            raise UncalculableError("a cell of an array formula that is not calculated")
        arrays = self.arrays_without_results(sheet)
        self.charge(len(arrays) // ARRAYS_PER_UNIT)
        array = next((array for array in arrays if array.contains(row, col)), None)
        if array is None:
            return None
        top, left = array.min_row, array.min_col
        anchor = sheet._cells.get((top, left))
        if anchor is None or not isinstance(anchor.value, ArrayFormula):
            return None
        self.cell_value(sheet, top, left)  # with the guards every formula has
        grid = self.spill_of(sheet, top, left, str(anchor.value.text))
        return self.sized(legacy_item(grid, row - top, col - left))

    def arrays_without_results(self, sheet: Worksheet) -> list[CellRange]:
        """The ranges of the array formulas that the file lacks a result for. They are calculated
        whole. An edit fills them before it calculates anything else, and has no stored results."""
        title = sheet.title
        if title not in self.uncalculated:
            stored = self.cached_by_sheet.get(title)
            if stored is None or not stored._cells:
                found = []
            elif isinstance(sheet._cells, LazyCells):
                found = array_ranges(sheet._cells.source.data)
            else:
                found = [
                    parse_range(cell.value.ref)
                    for cell in sheet._cells.values()
                    if isinstance(cell.value, ArrayFormula)
                ]
            found = [a for a in found if a.size > 1 and self.lacks_result(sheet, a)]
            self.uncalculated[title] = found
            areas = {(title, a.min_row, a.min_col): a for a in found}
            self.areas |= areas
            self.stale |= areas.keys()
        return self.uncalculated[title]

    def lacks_result(self, sheet: Worksheet, array: CellRange) -> bool:
        self.charge(array.size)
        stored = self.cached_by_sheet[sheet.title]
        for row in range(array.min_row, array.max_row + 1):
            for col in range(array.min_col, array.max_col + 1):
                cell = stored._cells.get((row, col)) if stored else None
                # A stored "" has no value but is marked as text.
                if cell is None or (cell.value is None and cell.data_type != "str"):
                    return True
                if (sheet.title, row, col) in self.stale:
                    return True
        return False

    def cached_value(self, sheet: Worksheet, row: int, col: int) -> Scalar:
        title = sheet.title
        if self.stale and (title, row, col) in self.stale:
            return None
        cached_sheet = self.cached_by_sheet.get(title)
        cell = cached_sheet._cells.get((row, col)) if cached_sheet else None
        return None if cell is None else constant(cell)

    def evaluate_cell(self, cell: Any) -> Scalar:
        if isinstance(cell.value, ArrayFormula):
            text = str(cell.value.text)
            return self.spill_of(cell.parent, cell.row, cell.column, text).rows[0][0]
        node = self.tree(cell)
        if isinstance(node, Binary) and node.op in ("+", "-"):
            left = self.operand(node.left, array=False)
            right = self.operand(node.right, array=False)
            shown = self.binary(node.op, left, right)
            if isinstance(shown, RefGrid):
                shown = self.intersect(shown)
            value: Scalar = shown.rows[0][0] if isinstance(shown, Grid) else shown
            if isinstance(value, float) and value != 0:
                value = snap(
                    node.op,
                    left if not isinstance(left, Grid) else None,
                    right if not isinstance(right, Grid) else None,
                    value,
                )
            return 0.0 if value is None else value
        shown = self.eval(node, array=False)
        if isinstance(shown, RefGrid):
            shown = self.intersect(shown)
        value = shown.rows[0][0] if isinstance(shown, Grid) else shown
        return 0.0 if value is None else value

    def spill_of(self, sheet: Worksheet, row: int, col: int, formula: str) -> Grid:
        key = (sheet.title, row, col)
        if key not in self.spills:
            self.spills[key] = self.spill(sheet, row, col, formula)
        return self.spills[key]

    def anchored(self, ref: Ref) -> Value:
        """What the spill reference ``A1#`` stands for: the range the formula in A1 filled.

        Where Excel stored the result, that is the stored array range; otherwise it is what
        the calculator gets for the formula.
        """
        if ref.top is None or ref.left is None or (ref.top, ref.left) != (ref.bottom, ref.right):
            raise UncalculableError("spill reference to something other than one cell")
        sheet = self.sheets_of(ref)[0]
        cell = sheet._cells.get((ref.top, ref.left))
        if cell is None or cell.data_type != "f":
            raise FormulaError(REF)
        if not isinstance(cell.value, ArrayFormula):
            return self.reference(ref)  # Excel: a formula that spills nothing fills its own cell
        self.arrays_without_results(sheet)
        legacy = (sheet.title, ref.top, ref.left) in self.areas
        if not legacy and self.cached_value(sheet, ref.top, ref.left) is None:
            return self.spill_of(sheet, ref.top, ref.left, str(cell.value.text))
        area = parse_range(cell.value.ref)
        return self.reference(
            replace(
                ref, top=area.min_row, left=area.min_col, bottom=area.max_row, right=area.max_col
            )
        )

    def spill(self, sheet: Worksheet, row: int, col: int, formula: str) -> Grid:
        """The array that a formula entered as a dynamic array formula in this cell produces."""
        tree = bind(parse(formula), self.workbook, sheet, row, col)
        outer = self.here
        self.arrays_without_results(sheet)
        area = self.areas.get((sheet.title, row, col))
        self.here = Position(sheet, row, col, array=True, area=area)
        try:
            with date_system(self.epoch):
                self.scheduler.calculate_precedents(tree, sheet)
                try:
                    value = self.eval(tree, array=True)
                except FormulaError as error:
                    value = error.error
        finally:
            self.here = outer
        if isinstance(value, Grid) and value.clipped:
            raise UncalculableError("whole rows or columns as the result of an array formula")
        rows = value.rows if isinstance(value, Grid) else [[value]]
        return Grid([[0 if item is None else item for item in line] for line in rows])

    def evaluate_formula(self, sheet: Worksheet, row: int, col: int, formula: str) -> Scalar:
        """The value of a formula as if it were written in this cell, which it does not replace."""
        tree = bind(parse(formula), self.workbook, sheet, row, col)
        outer = self.here
        self.here = Position(sheet, row, col)
        try:
            self.scheduler.calculate_precedents(tree, sheet)
            value = self.intersect(self.eval(tree, array=False))
        finally:
            self.here = outer
        return value if not isinstance(value, Grid) else value.rows[0][0]

    def extent(self, sheet: Worksheet) -> tuple[int, int]:
        """The last row and column that hold a cell, as `lazy_workbook.extent` gives them.

        openpyxl finds them by going through every cell, so they are remembered while the
        number of cells stays the same: calculating never removes cells, and a spilled result
        adds some.
        """
        count = cell_count(sheet)
        known = self.extents.get(sheet.title)
        if known is None or known[0] != count:
            row, column = extent(sheet)
            for array in self.arrays_without_results(sheet):
                row, column = max(row, array.max_row), max(column, array.max_col)
            known = count, (row, column)
            self.extents[sheet.title] = known
        return known[1]

    def sized(self, value: Scalar) -> Scalar:
        """Count produced text against the work limit, so arrays of long text stop."""
        if isinstance(value, str):
            self.charge(len(value) // TEXT_PER_UNIT)
        return value

    def counted(self, value: Value) -> Value:
        """Count an array against the work limit each time an operation hands it on, since
        whatever takes it next goes through its cells."""
        if isinstance(value, Grid):
            self.charge(value.height * value.width)
        return value

    def charge(self, units: int) -> None:
        # A request that is too big is refused without using up what is left for other cells.
        if self.work + units > self.max_work:
            raise UncalculableError("too much to calculate")
        self.work += units

    # -- references ------------------------------------------------------------------------

    def find_sheet(self, name: str) -> Worksheet:
        sheet = self.sheets.get(name.casefold())
        if sheet is None:
            raise FormulaError(REF)
        return sheet

    def sheets_of(self, ref: Ref) -> list[Worksheet]:
        if not ref.sheets:
            return [self.here.sheet]
        name = ref.sheets[0]
        if name.casefold() not in self.sheets and ":" in name:
            start, end = name.split(":", 1)
            if start.casefold() not in self.sheets:  # Start:Data!A10 can start at a name.
                raise UncalculableError("range between names or sheets")
            first, last = self.find_sheet(start), self.find_sheet(end)
            order = list(self.sheets.values())
            low, high = sorted((order.index(first), order.index(last)))
            return order[low : high + 1]
        return [self.find_sheet(name)]

    def reference(self, ref: Ref) -> RefGrid:
        sheets = self.sheets_of(ref)
        rows: list[list[Value]] = []
        for sheet in sheets:
            top = ref.top or 1
            left = ref.left or 1
            bottom = ref.bottom
            right = ref.right
            if bottom is None or right is None:
                # Only a whole-row or whole-column reference needs the sheet's extent, and
                # finding it counts the sheet's cells, which walks every row of a lazy sheet.
                last_row, last_column = self.extent(sheet)
                bottom = bottom or max(last_row, top)
                right = right or max(last_column, left)
            self.charge((bottom - top + 1) * (right - left + 1))
            for row in range(top, bottom + 1):
                rows.append([self.cell_value(sheet, row, col) for col in range(left, right + 1)])
        return RefGrid(
            rows,
            ref.top or 1,
            ref.left or 1,
            len(sheets),
            clipped_rows=ref.top is None or ref.bottom is None,
            clipped_cols=ref.left is None or ref.right is None,
            sheet=sheets[0].title if len(sheets) == 1 else None,
        )

    def intersect(self, value: Value) -> Value:
        """Excel's implicit intersection of a range with the formula's own cell."""
        if not isinstance(value, RefGrid):
            return value
        if value.total_rows == 1 and value.total_cols == 1:
            return value.rows[0][0]
        if value.sheets > 1:
            raise UncalculableError("3-D reference in a single-value position")
        row = self.here.row - value.top
        col = self.here.col - value.left
        if value.total_cols == 1:
            col = 0
        if value.total_rows == 1:
            row = 0
        # A whole row or column stops at the last used cell; beyond it the cells are blank.
        rows_in = 0 <= row < value.height
        cols_in = 0 <= col < value.width
        past_rows = value.clipped_rows and row >= value.height and cols_in
        past_cols = value.clipped_cols and col >= value.width and rows_in
        if rows_in and cols_in:
            return value.rows[row][col]
        if past_rows or past_cols:
            return None
        return VALUE

    def scope_of(self, name: str) -> dict[str, Any] | None:
        """The innermost LET or LAMBDA scope that declares the name."""
        return next((s for s in reversed(self.scopes) if name.casefold() in s), None)

    def name(self, node: Name, array: bool) -> Value:
        scope = self.scope_of(node.name)
        if scope is not None:
            found = scope[node.name.casefold()]
            return CALC if isinstance(found, Lambda) else self.counted(found)
        if self.name_depth >= MAX_NAME_DEPTH:
            raise UncalculableError("names nested too deeply")
        scope = self.find_sheet(node.sheet) if node.sheet else self.here.sheet
        tree, units = self.defined_tree(scope, node.name)
        # A name used many times, or names built from names, is evaluated every time it is
        # used, so each use counts what it evaluates.
        self.charge(units)
        self.name_depth += 1
        try:
            return self.eval(tree, array)
        finally:
            self.name_depth -= 1

    def defined_tree(self, scope: Worksheet, name: str) -> tuple[Node, int]:
        """The bound formula of a defined name used in the current cell, and its size."""
        here = self.here
        key = (scope.title, name.casefold(), here.sheet.title, here.row, here.col)
        if key not in self.names:
            defined = self.lookup_name(scope, name)
            tree = bind(parse(defined), self.workbook, here.sheet, here.row, here.col)
            if _has_relative_reference(tree):
                raise UncalculableError(f"name {name} uses relative references")
            self.names[key] = (tree, size(tree))
        return self.names[key]

    def is_defined(self, node: Name) -> bool:
        scope = self.find_sheet(node.sheet) if node.sheet else self.here.sheet
        try:
            self.lookup_name(scope, node.name)
        except FormulaError:
            return False
        return True

    def lookup_name(self, scope: Worksheet, name: str) -> str:
        for names in (scope.defined_names, self.workbook.defined_names):
            for key, defined in names.items():
                if key.casefold() == name.casefold():
                    if not defined.attr_text:
                        raise UncalculableError(f"name {name} without a definition")
                    return "=" + defined.attr_text
        # The parser reads "@A1" as a name.
        if name.startswith("@"):
            raise UncalculableError("operator @")
        raise FormulaError(NAME)

    # -- expressions -----------------------------------------------------------------------

    def eval(self, node: Node, array: bool = False) -> Value:
        match node:
            case Literal(value):
                return value
            case ErrorLiteral(code):
                if code not in ERRORS:
                    raise UncalculableError(f"error value {code}")
                return ERRORS[code]
            case Ref():
                try:
                    return self.reference(node)
                except FormulaError as error:
                    return error.error
            case Name():
                try:
                    return self.name(node, array)
                except FormulaError as error:
                    return error.error
            case Unary(op, operand):
                return self.counted(
                    elementwise(lambda v: apply_unary(op, v), self.operand(operand, array))
                )
            case Percent(operand):
                return self.counted(elementwise(apply_percent, self.operand(operand, array)))
            case Binary():
                base, chain = left_chain(node)
                value = self.eval(base, array)
                for step in chain:
                    if step.op == " ":
                        value = self.common_cells(value, self.eval(step.right, array))
                        continue
                    left = value if array else self.intersect(value)
                    value = self.binary(step.op, left, self.operand(step.right, array))
                return value
            case Call():
                return self.call(node, array)
            case ArrayLiteral(rows):
                return self.counted(Grid([[self.scalar(item) for item in row] for row in rows]))
        raise UncalculableError("unsupported syntax")

    def common_cells(self, left: Value, right: Value) -> Value:
        """The cells two references have in common, which is #NULL! when there are none."""
        if isinstance(left, ExcelError):
            return left
        if isinstance(right, ExcelError):
            return right
        if not isinstance(left, RefGrid) or not isinstance(right, RefGrid):
            return VALUE
        if left.sheet is None or right.sheet is None:
            raise UncalculableError("intersection of 3-D references")
        top, left_edge = max(left.top, right.top), max(left.left, right.left)
        bottom = min(left.top + left.total_rows, right.top + right.total_rows) - 1
        right_edge = min(left.left + left.total_cols, right.left + right.total_cols) - 1
        if left.sheet != right.sheet or top > bottom or left_edge > right_edge:
            return NULL
        rows: list[list[Value]] = [
            [_cell_of(left, r, c) for c in range(left_edge, right_edge + 1)]
            for r in range(top, bottom + 1)
        ]
        return RefGrid(rows, top, left_edge, 1, sheet=left.sheet)

    def binary(self, op: str, left: Value, right: Value) -> Value:
        if not isinstance(left, Grid) and not isinstance(right, Grid):
            value = apply_binary(op, left, right)
            return self.sized(value) if isinstance(value, str) else value
        return self.counted(
            elementwise(lambda a, b: self.sized(apply_binary(op, a, b)), left, right)
        )

    def operand(self, node: Node, array: bool) -> Value:
        value = self.eval(node, array)
        return value if array else self.intersect(value)

    def scalar(self, node: Node) -> Scalar:
        """Evaluate a node where one value is expected."""
        value = self.operand(node, array=False)
        if isinstance(value, Grid):
            raise UncalculableError("array where a single value is expected")
        return value

    def call(self, node: Call, array: bool) -> Value:
        spec = FUNCTIONS.get(node.name)
        if spec is None:
            scope = self.scope_of(node.name)
            lam = scope[node.name.casefold()] if scope else None
            if isinstance(lam, Lambda):
                return self.counted(run(self, lam, *(self.eval(arg, True) for arg in node.args)))
            raise UncalculableError(node.name)
        if node.name in FUTURE_FUNCTIONS and not node.prefixed:
            raise UncalculableError(f"{node.name} needs the {FUTURE_FUNCTIONS[node.name]} prefix")
        if not spec.min_args <= len(node.args) <= spec.max_args:
            raise UncalculableError(f"{node.name}: wrong number of arguments")
        self.charge(1)
        try:
            result = self.dispatch(spec, node.args, array)
        except FormulaError as error:
            return error.error
        except OverflowError:
            return NUM
        if isinstance(result, float) and not math.isfinite(result):
            return NUM
        if isinstance(result, str):
            self.sized(result)
        return self.counted(result)

    def dispatch(self, spec: Function, args: tuple[Node, ...], array: bool) -> Value:
        if spec.kind == "lazy":
            # In an ordinary formula, IF and its like take single values even inside SUMPRODUCT,
            # though not in the body of a LAMBDA. SUMIF and AVERAGEIF do take several there.
            in_arrays = array and (
                self.here.array or bool(self.scopes) or spec.name in SINGLE_VALUES
            )
            outer, self.array_mode = self.array_mode, in_arrays
            try:
                return spec.call(self, *args)
            finally:
                self.array_mode = outer
        values = [
            spec.omitted[index]
            if index in spec.omitted and arg == Literal(None)
            else self.eval(arg, array or spec.array_at(index))
            for index, arg in enumerate(args)
        ]
        if spec.kind in ("scalar", "check"):
            return self.call_scalar(spec, values, array)
        # An ordinary formula takes a single value for XLOOKUP, even inside SUMPRODUCT.
        each = array and (self.here.array or spec.name != "XLOOKUP")
        position = _lifted(spec.name, values) if each else None
        if position is None:
            return self.run(spec, values)
        head, tail = values[:position], values[position + 1 :]
        return self.lift(
            lambda value: self.run(spec, [*head, value, *tail]), values[position], *head, *tail
        )

    def run(self, spec: Function, values: list[Value]) -> Value:
        values = [readable(spec.name, value) for value in values]
        if spec.cost is not None:
            self.charge(spec.cost(*values))
        if spec.kind == "eager":
            for value in values:
                if isinstance(value, ExcelError):
                    return value
        before = terms()
        try:
            return spec.call(*values)
        finally:
            self.charge((terms() - before) // TERMS_PER_UNIT)

    def lift(self, call: Callable[[Scalar], Value], array: Value, *others: Value) -> Value:
        """The results of ``call`` for each value of an array given where one value is expected.

        Every call goes through ``others``, the function's other arguments, so it counts them.
        """
        if isinstance(array, Grid) and array.clipped:
            raise UncalculableError("whole row or column where a single value is expected")
        # A text criterion or search key can be compared with every cell of a range.
        # For COUNTIFS and friends that includes criteria that aren't being lifted.
        longest = max(cells(v) for v in others)
        units = 1
        for other in others:
            count = cells(other)
            repeats = longest if count == 1 else 1
            units += count + repeats * (text_length(other) // TEXT_PER_UNIT)

        @lru_cache(maxsize=None, typed=True)  # values such as departments repeat
        def once(value: Scalar) -> Scalar:
            comparisons = longest * (len(value) // TEXT_PER_UNIT) if isinstance(value, str) else 0
            self.charge(units + comparisons)
            try:
                result = scalar(call(value))
            except FormulaError as error:
                return error.error
            except OverflowError:
                return NUM
            return NUM if isinstance(result, float) and not math.isfinite(result) else result

        return elementwise(lambda value: self.sized(once(value)), array)

    def call_scalar(self, spec: Function, values: list[Value], array: bool) -> Value:
        if not array:
            values = [self.intersect(value) for value in values]
            if any(isinstance(value, Grid) for value in values):
                raise UncalculableError("array where a single value is expected")

        def apply(*scalars: Scalar) -> Scalar:
            if spec.kind == "scalar":
                for value in scalars:
                    if isinstance(value, ExcelError):
                        return value
            if spec.cost is not None:
                self.charge(spec.cost(*scalars))
            before = terms()
            try:
                return self.sized(spec.call(*scalars))
            except FormulaError as error:
                return error.error
            except OverflowError:
                return NUM
            finally:
                self.charge((terms() - before) // TERMS_PER_UNIT)

        return elementwise(apply, *values)


def _lifted(name: str, values: list[Value]) -> int | None:
    """The position of an argument that is an array where the function takes a single value."""
    if name in _NOT_FOR_EACH:
        return None
    singles = [i for i in SINGLE_VALUES.get(name, ()) if i < len(values) and _is_array(values[i])]
    if len(singles) > 1 or (singles and singles[0] > 0 and name in _FIRST_FOR_EACH):
        raise UncalculableError("an array where a single value is expected")
    return singles[0] if singles else None


def _is_array(value: Value) -> bool:
    return isinstance(value, Grid) and value.total_rows * value.total_cols > 1


def _cell_of(grid: RefGrid, row: int, col: int) -> Scalar:
    """The value at a sheet position of a grid; past its read cells it is blank."""
    r, c = row - grid.top, col - grid.left
    return grid.rows[r][c] if r < grid.height and c < grid.width else None  # pyright: ignore[reportReturnType]


def _has_relative_reference(node: Node) -> bool:
    match node:
        case Ref():
            return node.relative
        case Unary(_, operand) | Percent(operand):
            return _has_relative_reference(operand)
        case Binary():
            base, chain = left_chain(node)
            return _has_relative_reference(base) or any(
                _has_relative_reference(step.right) for step in chain
            )
        case Call():
            return any(_has_relative_reference(arg) for arg in node.args)
        case _:
            return False
