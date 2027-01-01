"""Results for formula cells that Excel has not calculated yet."""

import datetime as dt
import logging
from contextlib import suppress
from typing import cast

from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles.numbers import is_date_format, is_timedelta_format
from openpyxl.worksheet._read_only import ReadOnlyWorksheet
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.engine import Engine
from excel_mcp.calc.values import MAX_ARRAY_CELLS, ExcelError, Scalar, UncalculableError
from excel_mcp.date_cells import from_serial
from excel_mcp.errors import InvalidArgumentError, LimitExceededError
from excel_mcp.operations import cells
from excel_mcp.operations.cells import RangeData
from excel_mcp.operations.comparison import FormulaResults, date_epoch
from excel_mcp.operations.spill import is_free, legacy_item
from excel_mcp.package.arrays import legacy_anchors
from excel_mcp.refs import CellRange, cell_name, parse_range
from excel_mcp.text_budget import CHARS_PER_CELL
from excel_mcp.values import CellValue
from excel_mcp.workspace import Workspace, get_sheet, get_streamed_sheet

logger = logging.getLogger(__name__)

MAX_LISTED = 20


def read_calculated(
    workspace: Workspace,
    path: str,
    sheet: str,
    ref: str | None,
    max_cells: int,
    errors: set[str] | None = None,
    dates: set[str] | None = None,
) -> RangeData:
    """Read values as Excel last stored them; calculate formulas that have no stored result.

    The window is streamed. Only when it holds such formulas is the workbook loaded in full,
    because evaluating a formula needs the cells it refers to, wherever they are. ``errors``,
    if given, collects the cells whose value is an error rather than text that reads the same;
    ``dates`` collects the cells whose value is a date, time or elapsed duration rather than
    text or a plain number.
    """
    binary = workspace.is_binary(path)

    def used_range() -> CellRange:
        # One found from stored results alone would miss formulas never calculated.
        with workspace.stream(path, data_only=binary) as formulas:
            return cells.streamed_used_range(get_streamed_sheet(formulas, sheet))

    window = str(cells.read_window(ref, used_range))
    with workspace.stream(path, data_only=True) as stored:
        stored_sheet = get_streamed_sheet(stored, sheet)
        data = cells.read_range(stored_sheet, window, max_cells, errors, dates)
        area = parse_range(data.range)
    if binary:  # every formula cell of an .xlsb file holds a result
        return data
    with workspace.stream(path) as formulas:
        formula_cells, entered, anchors = _formulas(get_streamed_sheet(formulas, sheet), area)
    missing = [(row, col) for row, col in formula_cells if _stored(data, area, row, col) is None]
    if entered or anchors:
        with workspace.stream(path, data_only=True) as stored:
            outside = _without_result(get_streamed_sheet(stored, sheet), entered + anchors)
        missing += [at for at in outside if at in entered]
        anchors = [at for at in outside if at in anchors]
    errors = set() if errors is None else errors
    dates = set() if dates is None else dates
    if missing:
        _fill(workspace, path, sheet, data, missing, errors, dates)
    if anchors:
        # A page that reads without these formulas must not fail because of them.
        with suppress(LimitExceededError):
            _fill_from_outside(workspace, path, sheet, data, anchors, errors, dates)
    return data


def formula_values(
    workspace: Workspace, path: str, sheet: Worksheet, area: CellRange
) -> FormulaResults:
    """The results of the formula cells in ``area``, and of its empty cells that an array formula
    fills, with errors as ExcelError, dates as datetimes and elapsed time as timedeltas.

    Reads the saved file, so call it before changes made in the same edit are saved.
    """
    filled = [
        parse_range(anchor.value.ref)
        for anchor in legacy_anchors(cast(Workbook, sheet.parent))
        if anchor.parent is sheet and isinstance(anchor.value, ArrayFormula)
    ]
    filled = [array for array in filled if array.overlaps(area)]
    formula_cells = [
        (cell, row_number, col_number)
        for row_number, row in enumerate(
            sheet.iter_rows(
                min_row=area.min_row,
                max_row=area.max_row,
                min_col=area.min_col,
                max_col=area.max_col,
            ),
            start=area.min_row,
        )
        for col_number, cell in enumerate(row, start=area.min_col)
        if cell.data_type == "f"
        or (cell.value is None and any(a.contains(row_number, col_number) for a in filled))
    ]
    if not formula_cells:
        return {}
    errors: set[str] = set()
    dates: set[str] = set()
    try:
        limit = max(area.size, workspace.limits.max_cells)
        data = read_calculated(workspace, path, sheet.title, str(area), limit, errors, dates)
    except LimitExceededError as error:
        raise LimitExceededError(
            f"{error} Calculating the formulas of {area} needs the cells in memory because "
            "the file stores no results for them. Open the workbook in Excel and save it, or "
            "use a smaller range."
        ) from None
    if data.next_range:
        raise LimitExceededError(
            f"{area} has formulas and more than {limit * CHARS_PER_CELL:,} characters of text, the "
            "limit per call. Use a smaller range or raise --max-cells."
        )
    if data.uncalculated:
        cells_list = ", ".join(data.uncalculated)
        raise InvalidArgumentError(
            f"The result of formulas in {cells_list} is unknown until Excel recalculates, so "
            "this cannot use them."
        )
    results: FormulaResults = {}
    for cell, row, col in formula_cells:
        value = _stored(data, parse_range(data.range), row, col)
        if value is None and cell.data_type != "f":
            continue
        if cell.coordinate in errors:
            value = ExcelError(str(value))
        elif cell.coordinate in dates:
            if isinstance(value, str):
                value = _moment(value)
            elif isinstance(value, int | float) and not isinstance(value, bool):
                value = dt.timedelta(seconds=value)
        results[cell.coordinate] = value
    return results


def _moment(text: str) -> str | dt.datetime | dt.time:
    """The date or time ``read_calculated`` returned as ISO text; text that is neither stays."""
    for parse in (dt.datetime.fromisoformat, dt.time.fromisoformat):
        try:
            return parse(text)
        except ValueError:
            continue
    return text


def _formulas(
    sheet: ReadOnlyWorksheet, area: CellRange
) -> tuple[list[tuple[int, int]], list[tuple[int, int]], list[tuple[int, int]]]:
    """The formula cells in ``area``, and those above or left of it: the array formulas entered
    in a range that reaches into it, and the dynamic ones, whose spill could. One pass, as
    streaming reads the rows above the area anyway."""
    # Without dimensions rows end at their last cell, so a far-off page is not padded to it.
    sheet.reset_dimensions()
    inside, entered, before = [], [], []
    for row_number, row in enumerate(sheet.iter_rows(max_row=area.max_row), start=1):
        for col_number, cell in enumerate(row[: area.max_col], start=1):
            if cell.data_type != "f":
                continue
            if area.contains(row_number, col_number):
                inside.append((row_number, col_number))
            elif isinstance(cell.value, ArrayFormula):
                array = parse_range(cell.value.ref)
                if array.size == 1:
                    before.append((row_number, col_number))
                elif array.overlaps(area):
                    entered.append((row_number, col_number))
    return inside, entered, before


def _without_result(
    sheet: ReadOnlyWorksheet, anchors: list[tuple[int, int]]
) -> list[tuple[int, int]]:
    wanted = set(anchors)
    sheet.reset_dimensions()
    rows = sheet.iter_rows(max_row=max(row for row, _ in anchors), values_only=True)
    for row_number, row in enumerate(rows, start=1):
        for col_number, value in enumerate(row, start=1):
            if value is not None:
                wanted.discard((row_number, col_number))
    return sorted(wanted)


def _stored(data: RangeData, area: CellRange, row: int, col: int) -> CellValue:
    values = data.values
    line = values[row - area.min_row] if row - area.min_row < len(values) else []
    return line[col - area.min_col] if col - area.min_col < len(line) else None


def _fill(
    workspace: Workspace,
    path: str,
    sheet: str,
    data: RangeData,
    missing: list[tuple[int, int]],
    errors: set[str],
    dates: set[str],
) -> None:
    area = parse_range(data.range)
    unresolved: dict[str, str] = {}
    with workspace.read_lazy(path) as (stored, formulas):
        target = get_sheet(formulas, sheet)
        engine = Engine(stored, formulas, workspace.display(workspace.resolve(path)))
        for row, col in missing:
            if _is_empty_text(get_sheet(stored, sheet), row, col):
                if area.contains(row, col):
                    _put(data, area, row, col, "")
                continue
            cell = target._cells[(row, col)]
            try:
                if isinstance(cell.value, ArrayFormula):
                    _fill_spill(engine, cast(Cell, cell), data, area, errors, dates)
                else:
                    result = engine.calculate(target, row, col)
                    _put_result(data, area, (row, col), result, cast(Cell, cell), errors, dates)
            except UncalculableError as reason:
                unresolved[cell_name(row, col)] = str(reason)
    if unresolved:
        listed = dict(list(unresolved.items())[:MAX_LISTED])
        if len(unresolved) > MAX_LISTED:
            listed["..."] = f"{len(unresolved) - MAX_LISTED} more"
        data.uncalculated = listed


def _fill_from_outside(
    workspace: Workspace,
    path: str,
    sheet: str,
    data: RangeData,
    anchors: list[tuple[int, int]],
    errors: set[str],
    dates: set[str],
) -> None:
    """Add what the formulas at ``anchors``, outside the page, spill into it.

    They have their own engine, so they take no work from the formulas of the page.
    """
    area = parse_range(data.range)
    with workspace.read_lazy(path) as (stored, formulas):
        target = get_sheet(formulas, sheet)
        engine = Engine(stored, formulas, workspace.display(workspace.resolve(path)))
        for row, col in anchors:
            # An array is built before it is charged: stop while there is room for any array.
            if engine.work + MAX_ARRAY_CELLS > engine.max_work:
                break
            try:
                _fill_spill(
                    engine, cast(Cell, target._cells[(row, col)]), data, area, errors, dates
                )
            except Exception as error:
                # As in the scheduler: a formula can fail in ways such as recursion limits.
                # How far this one would spill is unknown, so there is nothing to report.
                logger.debug("spill calculation failed: %s", type(error).__name__)


def _is_empty_text(stored: Worksheet, row: int, col: int) -> bool:
    """Whether Excel stored the result "", which openpyxl reads as no value at all.

    Excel stores a formula that returns "" as a text result without content; a formula that was
    never calculated has no result element, and only that one needs calculating.
    """
    cell = stored._cells.get((row, col))
    return cell is not None and cell.data_type == "str"


def _fill_spill(
    engine: Engine,
    anchor: Cell,
    data: RangeData,
    area: CellRange,
    errors: set[str],
    dates: set[str],
) -> None:
    """Show an array formula and what it spills into, as Excel would once it calculated it."""
    sheet = cast(Worksheet, anchor.parent)
    formula = cast(ArrayFormula, anchor.value)
    if (array := parse_range(formula.ref)).size > 1:
        _fill_entered(engine, anchor, array, data, area, errors, dates)
        return
    grid = engine.spill(sheet, anchor.row, anchor.column, str(formula.text))
    spilled = CellRange(
        anchor.row, anchor.column, anchor.row + grid.height - 1, anchor.column + grid.width - 1
    )
    if spilled.max_row < area.min_row or spilled.max_col < area.min_col:
        return  # an outside formula whose spill stops short of the page
    if not is_free(sheet, spilled, anchor):
        if area.contains(anchor.row, anchor.column):
            at, spill = (anchor.row, anchor.column), ExcelError("#SPILL!")
            _put_result(data, area, at, spill, anchor, errors, dates)
        return
    for row_offset, line in enumerate(grid.rows):
        for col_offset, item in enumerate(line):
            row, col = anchor.row + row_offset, anchor.column + col_offset
            first_cell = row_offset == col_offset == 0
            if area.contains(row, col) and (first_cell or _stored(data, area, row, col) is None):
                _put_result(data, area, (row, col), item, anchor, errors, dates)


def _fill_entered(
    engine: Engine,
    anchor: Cell,
    array: CellRange,
    data: RangeData,
    area: CellRange,
    errors: set[str],
    dates: set[str],
) -> None:
    """Show the part of a legacy array formula, entered in the range ``array``, that is in
    ``area``. Each of its cells has a format of its own."""
    sheet = cast(Worksheet, anchor.parent)
    engine.areas = {(sheet.title, anchor.row, anchor.column): array}
    try:
        formula = str(cast(ArrayFormula, anchor.value).text)
        grid = engine.spill(sheet, anchor.row, anchor.column, formula)
    finally:
        engine.areas = {}
    for row in range(max(array.min_row, area.min_row), min(array.max_row, area.max_row) + 1):
        for col in range(max(array.min_col, area.min_col), min(array.max_col, area.max_col) + 1):
            if _stored(data, area, row, col) is None:
                item = legacy_item(grid, row - array.min_row, col - array.min_col)
                cell = cast(Cell, sheet.cell(row, col))
                _put_result(data, area, (row, col), item, cell, errors, dates)


def _put_result(
    data: RangeData,
    area: CellRange,
    at: tuple[int, int],
    result: Scalar,
    formula: Cell,
    errors: set[str],
    dates: set[str],
) -> None:
    """Show a result of the cell ``formula``, in whose number format it is a date or a number."""
    number_format = formula.number_format
    if isinstance(result, ExcelError):
        errors.add(cell_name(*at))
        value = result.code
    elif result is None or isinstance(result, bool | str):
        value = result
    else:
        value = float(f"{result:.15g}")
        value = int(value) if value == int(value) and abs(value) < 1e15 else value
        if is_date_format(number_format):
            epoch = date_epoch(cast(Worksheet, formula.parent))
            moment = from_serial(result, epoch, timedelta=is_timedelta_format(number_format))
            if not isinstance(moment, int | float):
                dates.add(cell_name(*at))
                value = cells.dated(moment, number_format, epoch)
    _put(data, area, *at, value)


def _put(data: RangeData, area: CellRange, row: int, col: int, value: CellValue) -> None:
    values = data.values
    while len(values) <= row - area.min_row:
        values.append([])
    line = values[row - area.min_row]
    while len(line) <= col - area.min_col:
        line.append(None)
    line[col - area.min_col] = value
