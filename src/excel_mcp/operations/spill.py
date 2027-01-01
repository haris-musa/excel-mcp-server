"""Dynamic array formulas: storing a formula that spills the way Excel does."""

from decimal import Decimal
from typing import cast

from openpyxl import Workbook
from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.cells import CellKey
from excel_mcp.calc.dynamic import is_dynamic_array
from excel_mcp.calc.engine import MAX_WORK, Engine
from excel_mcp.calc.parser import Name
from excel_mcp.calc.values import NA, ExcelError, Grid, Scalar, UncalculableError
from excel_mcp.config import Limits
from excel_mcp.errors import LimitExceededError
from excel_mcp.package import CellMark, arrays, state_of
from excel_mcp.refs import MAX_COLUMN, MAX_ROW, CellRange, parse_range
from excel_mcp.values import store_value

STORED_ERRORS = frozenset(["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"])
REFRESH_WORK = 20_000_000  # work over all array formulas: a few times one full read
FORMULA_WORK = 100  # what starting the calculation of one formula takes


def spill_formulas(sheet: Worksheet, cells: list[Cell], max_cells: int) -> list[str]:
    """Store each of the formulas that Excel would spill as a dynamic array formula.

    The formula's cell gets the array formula with the range it fills, and the cells in
    that range get the results, as Excel saves them. Where the calculator cannot tell what
    a formula returns, only its own cell is declared; Excel works out the rest when it
    opens the file. A range that holds data is not overwritten: Excel shows #SPILL! there,
    and the cell is returned among those whose formulas are blocked.
    """
    workbook = cast(Workbook, sheet.parent)
    resolve = _name_resolver(workbook, sheet)
    engine: Engine | None = None
    blocked = []
    for cell in cells:
        formula = cell.value
        if not (isinstance(formula, str) and is_dynamic_array(formula, resolve)):
            continue
        engine = engine or Engine(Workbook(), workbook)
        try:
            grid: Grid | None = engine.spill(sheet, cell.row, cell.column, formula)
        except UncalculableError:
            grid = None
        if grid is not None and _has_new_errors(grid):
            grid = None
        if not _store(sheet, cell, formula, grid, max_cells):
            blocked.append(cell.coordinate)
    return blocked


class _Refresh:
    """Recalculates array formulas within one limit on the work, however many there are."""

    def __init__(self, workbook: Workbook, max_cells: int) -> None:
        self.workbook = workbook
        self.max_cells = max_cells
        self.work_left = REFRESH_WORK
        self.areas = legacy_areas(workbook)
        self.unknown: set[CellKey] = set()

    def dynamic(self, anchor: Cell) -> str:
        formula, grid = self._calculate(anchor)
        sheet = cast(Worksheet, anchor.parent)
        if grid is None:
            marks = state_of(self.workbook).sheet(sheet).marks
            spilled = [cell for mark in marks if mark.cell is anchor for cell, _ in mark.spill]
            self.unknown |= {(sheet.title, cell.row, cell.column) for cell in spilled}
        _store(sheet, anchor, formula, grid, self.max_cells)
        return repr(grid.rows if grid else None)

    def legacy(self, anchor: Cell, area: CellRange) -> str:
        self.work_left -= area.size
        _, grid = self._calculate(anchor)
        sheet = cast(Worksheet, anchor.parent)
        _fill_legacy(sheet, anchor, area, grid)
        if grid is None:
            self.unknown |= {
                (sheet.title, row, col)
                for row in range(area.min_row, area.max_row + 1)
                for col in range(area.min_col, area.max_col + 1)
            }
        return repr(grid.rows if grid else None)

    def _calculate(self, anchor: Cell) -> tuple[str, Grid | None]:
        formula = str(cast(ArrayFormula, anchor.value).text)
        self.work_left -= FORMULA_WORK
        if self.work_left <= 0:
            return formula, None
        engine = Engine(Workbook(), self.workbook, max_work=min(self.work_left, MAX_WORK))
        engine.areas = self.areas
        engine.unknown = self.unknown
        try:
            grid = engine.spill(cast(Worksheet, anchor.parent), anchor.row, anchor.column, formula)
        except UncalculableError:
            return formula, None
        finally:
            self.work_left -= engine.work
        if _has_new_errors(grid) or grid.height * grid.width > self.max_cells:
            return formula, None
        return formula, grid


def refresh_spills(workbook: Workbook, limits: Limits) -> set[CellKey]:
    """Recalculate the stored results of every array formula in the workbook.

    Their values are cached in the cells, so they are stale once anything they use changed.
    A dynamic array formula's result is calculated again and its spill range resized as Excel
    does, including #SPILL! where cells are in the way; a legacy (Ctrl+Shift+Enter) formula
    fills its declared range. A result the calculator cannot reproduce, or has no work left
    for, is dropped: Excel calculates it when it opens the file. Returns the cells that were
    emptied for that, where formulas that use them have no result either.
    """
    dynamic = arrays.dynamic_anchors(workbook)
    legacy = [
        (cell, parse_range(cast(ArrayFormula, cell.value).ref))
        for cell in arrays.legacy_anchors(workbook)
    ]
    _check_areas(legacy, limits)
    refresh = _Refresh(workbook, limits.max_cells)
    previous = None
    for _ in range(max(len(dynamic) + len(legacy), 1)):
        # A formula can use the results of another, so repeat until they settle.
        results = [refresh.dynamic(cell) for cell in dynamic]
        results += [refresh.legacy(cell, area) for cell, area in legacy]
        if len(results) < 2 or results == previous:
            break
        previous = results
    return refresh.unknown


def legacy_areas(workbook: Workbook) -> dict[CellKey, CellRange]:
    """The range each legacy array formula over several cells was entered in."""
    return {
        (cast(Worksheet, cell.parent).title, cell.row, cell.column): parse_range(
            cast(ArrayFormula, cell.value).ref
        )
        for cell in arrays.legacy_anchors(workbook)
    }


def _check_areas(legacy: list[tuple[Cell, CellRange]], limits: Limits) -> None:
    """Filling an array formula creates every cell it declares, whether the file has it or not."""
    for cell, area in legacy:
        if area.size > limits.max_cells:
            raise LimitExceededError(
                f"The array formula in {cell.coordinate} covers {area.size:,} cells; at most "
                f"{limits.max_cells:,} cells can be written per call. Raise --max-cells."
            )
    total = sum(area.size for _, area in legacy)
    if total > limits.max_loaded_cells:
        raise LimitExceededError(
            f"The array formulas of the workbook cover {total:,} cells, more than the "
            f"{limits.max_loaded_cells:,} that can be loaded. Raise --max-loaded-cells."
        )


def _fill_legacy(sheet: Worksheet, anchor: Cell, area: CellRange, grid: Grid | None) -> None:
    """Fill the range of a legacy array formula as Excel does."""
    for row in range(area.min_row, area.max_row + 1):
        for col in range(area.min_col, area.max_col + 1):
            target = sheet._cells.get((row, col))
            if target is anchor or isinstance(target, MergedCell):
                continue
            target = cast(Cell, sheet.cell(row, col))
            if grid is None:
                target.value = None
                continue
            _store_item(target, legacy_item(grid, row - area.min_row, col - area.min_col))


def legacy_item(grid: Grid, row: int, col: int) -> Scalar:
    """What a legacy array formula gives the cell ``row`` rows below and ``col`` columns right of
    its first one: a single row or column is repeated, and any other array that is smaller
    leaves #N/A."""
    line = 0 if grid.total_rows == 1 else row
    place = 0 if grid.total_cols == 1 else col
    held = line < grid.total_rows and place < grid.total_cols
    return grid.at(line, place) if held else NA


def _has_new_errors(grid: Grid) -> bool:
    """Whether a result holds an error such as #CALC! that a file cannot store as a value.

    Excel saves those with a rich value this server does not write; it calculates them
    again when it opens the file, so nothing is stored for the formula.
    """
    return any(
        isinstance(item, ExcelError) and item.code not in STORED_ERRORS
        for line in grid.rows
        for item in line
    )


def _store(sheet: Worksheet, cell: Cell, formula: str, grid: Grid | None, max_cells: int) -> bool:
    """Store a formula; False if cells in its way hold data, so that it could not spill."""
    package = state_of(cast(Workbook, sheet.parent)).sheet(sheet)
    for earlier in (m for m in package.marks if m.cell is cell):
        arrays.release(earlier)
    height, width = (grid.height, grid.width) if grid else (1, 1)
    if height * width > max_cells:
        raise LimitExceededError(
            f"The formula in {cell.coordinate} returns {height * width:,} values; "
            f"at most {max_cells:,} cells can be written per call."
        )
    area = CellRange(cell.row, cell.column, cell.row + height - 1, cell.column + width - 1)
    fits = grid is not None and is_free(sheet, area, cell)
    if not fits:
        area = CellRange(cell.row, cell.column, cell.row, cell.column)
    cell.value = ArrayFormula(str(area), formula)
    mark = CellMark(cell, dynamic=True, value=(cell.value, cell.data_type))
    if grid is not None and fits:
        mark.cached = cached(grid.rows[0][0])
        mark.spill = _fill(sheet, cell, grid)
    package.mark(mark)
    return grid is None or fits


def is_free(sheet: Worksheet, area: CellRange, anchor: Cell) -> bool:
    """Whether the cells a formula would spill into are empty, so that it can."""
    if area.max_row > MAX_ROW or area.max_col > MAX_COLUMN:
        return False
    for row in range(area.min_row, area.max_row + 1):
        for col in range(area.min_col, area.max_col + 1):
            other = sheet._cells.get((row, col))
            if other is None or other is anchor:
                continue
            if isinstance(other, MergedCell) or other.value is not None:
                return False
    return True


def _fill(sheet: Worksheet, anchor: Cell, grid: Grid) -> list[tuple[Cell, object]]:
    spilled = []
    for row_offset, line in enumerate(grid.rows):
        for col_offset, item in enumerate(line):
            if row_offset == 0 and col_offset == 0:
                continue
            target = cast(Cell, sheet.cell(anchor.row + row_offset, anchor.column + col_offset))
            _store_item(target, item)
            if target.data_type == "s":
                target.data_type = "str"  # how Excel stores the text a formula spilled
            spilled.append((target, (target.value, target.data_type)))
    return spilled


def _store_item(cell: Cell, item: Scalar) -> None:
    if isinstance(item, ExcelError):
        cell.value = item.code
    else:
        store_value(cell, _stored(item))


def _stored(item: Scalar) -> str | int | float | bool:
    if isinstance(item, ExcelError):
        return item.code
    if item is None:
        return 0
    if isinstance(item, Decimal):
        return float(item)
    return item if isinstance(item, bool | str) else _number(item)


def _number(value: float) -> int | float:
    number = float(f"{value:.15g}")
    return int(number) if number == int(number) and abs(number) < 1e15 else number


def cached(item: Scalar) -> tuple[str, str]:
    """A result as the ``t`` and ``<v>`` Excel stores for a formula cell."""
    stored = _stored(item)
    if isinstance(item, ExcelError):
        return "e", item.code
    if isinstance(stored, bool):
        return "b", "1" if stored else "0"
    if isinstance(stored, str):
        return "str", stored
    return "n", repr(stored)


def _name_resolver(workbook: Workbook, sheet: Worksheet):
    def resolve(name: Name) -> str | None:
        scope = workbook[name.sheet] if name.sheet in workbook.sheetnames else sheet
        for names in (scope.defined_names, workbook.defined_names):
            for key, defined in names.items():
                if key.casefold() == name.name.casefold() and defined.attr_text:
                    return defined.attr_text
        return None

    return resolve
