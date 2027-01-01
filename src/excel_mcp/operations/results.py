"""Storing the results of formulas in the file, as Excel does when it saves."""

from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_mcp.calc.cells import CellKey
from excel_mcp.calc.engine import Engine
from excel_mcp.calc.values import ExcelError, UncalculableError
from excel_mcp.lazy_workbook import held_cells
from excel_mcp.operations.spill import STORED_ERRORS, cached, legacy_areas
from excel_mcp.package import arrays, state_of
from excel_mcp.workspace import worksheets

SAVE_WORK = 1_000_000  # a quarter of what a read may use, since every edit pays it


def store_results(workbook: Workbook, unknown: set[CellKey]) -> None:
    """Have each formula saved with the result the calculator gets for it.

    Readers that do not calculate show the stored result: Excel in Protected View, previews,
    openpyxl. Excel still recalculates when it opens the file. A formula the calculator cannot
    reproduce within a work limit of about a second is saved without a result, as before.
    The cells a dynamic array formula fills, and the others of a legacy one, got theirs when
    the spills were refreshed, except the ``unknown`` ones.
    """
    engine = Engine(Workbook(), workbook, max_work=SAVE_WORK)
    engine.unknown = unknown
    engine.areas = legacy_areas(workbook)
    refreshed = {id(cell) for cell in arrays.dynamic_anchors(workbook)}
    state = state_of(workbook)
    for sheet in worksheets(workbook):
        results = {}
        for cell in held_cells(sheet).values():
            if cell.data_type != "f" or not isinstance(cell.value, str | ArrayFormula):
                continue
            if id(cell) in refreshed:
                continue
            try:
                result = engine.calculate(sheet, cell.row, cell.column)
            except UncalculableError:
                continue
            if isinstance(result, ExcelError) and result.code not in STORED_ERRORS:
                continue
            results[cell.coordinate] = cached(result)
        state.sheet(sheet).results = results
