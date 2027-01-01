"""Copying a worksheet the way Excel's Move or Copy > Create a copy does."""

# pyright: reportAttributeAccessIssue=false
# openpyxl's stubs lack the private members of worksheets and of its sheet copy.

from copy import copy, deepcopy

from openpyxl.workbook import Workbook
from openpyxl.worksheet.copier import WorksheetCopy
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp import lazy_lines
from excel_mcp.errors import LimitExceededError
from excel_mcp.formulas import storable_formula, storable_operand
from excel_mcp.lazy_edit import RowDimensions
from excel_mcp.lazy_workbook import LazyCells, cell_count
from excel_mcp.operations import chartex
from excel_mcp.operations.cells import parsed_cells
from excel_mcp.operations.sheet_refs import SheetCopyRefs
from excel_mcp.operations.sheet_shapes import copy_shapes, copy_sheet_elements
from excel_mcp.operations.sheets import validate_sheet_name
from excel_mcp.operations.slicer_manage import copy_slicers
from excel_mcp.operations.tables import next_table_name, taken_names
from excel_mcp.operations.workbook_rewrite import rule_points
from excel_mcp.package import arrays, charts, extensions, state_of
from excel_mcp.rewrite import chart_references, folded
from excel_mcp.workspace import get_sheet


def copy_sheet(workbook: Workbook, name: str, new_name: str, max_cells: int) -> list[str]:
    """Add a copy of a sheet at the end of the workbook. Returns what could not be copied."""
    source = get_sheet(workbook, name)
    cells = cell_count(source)
    if cells > max_cells:
        raise LimitExceededError(
            f"Sheet {name!r} has {cells:,} cells; at most {max_cells:,} can be copied."
        )
    validate_sheet_name(new_name, workbook.sheetnames)
    target = workbook.create_sheet(new_name)
    _Copy(source, target).copy_worksheet()
    tables = _copy_tables(workbook, source, target)
    refs = SheetCopyRefs(source.title, target.title, tables, folded(workbook.sheetnames))
    _copy_formulas(workbook, target, refs)
    _copy_rules(workbook, source, target, refs)
    _copy_extensions(workbook, source, target, refs)
    _copy_names(workbook, source, target, refs)
    _copy_sheet_settings(source, target)
    _copy_drawings(workbook, source, target, refs)
    _copy_pivots(source, target)
    arrays.copy_marks(source, target)
    copy_slicers(workbook, source, target, tables)
    return copy_sheet_elements(workbook, source, target)


class _Copy(WorksheetCopy):
    """openpyxl's copy of a sheet, which shares what a large sheet's rows hold that was not
    parsed with the original, as XML."""

    def _copy_cells(self) -> None:
        cells = self.source._cells
        if not isinstance(cells, LazyCells):
            super()._copy_cells()
            return
        self.target._cells = lazy_lines.copied(cells, self.target)
        self.target.row_dimensions = RowDimensions(self.target)
        self.target._current_row = cells.extent()[0]
        self.source._cells = cells.held()
        try:
            super()._copy_cells()
        finally:
            self.source._cells = cells


def _copy_tables(workbook: Workbook, source: Worksheet, target: Worksheet) -> dict[str, str]:
    """Copies get new names, Excel-style: the table's name followed by the next free number."""
    taken = taken_names(workbook)
    renamed: dict[str, str] = {}
    for table in source.tables.values():
        new_name = next_table_name(table.displayName, taken)
        taken.add(new_name.casefold())
        renamed[table.displayName.casefold()] = new_name
        clone = deepcopy(table)
        clone.name = clone.displayName = new_name
        if clone.tableType == "queryTable":
            # Excel copies the query as well, inside the Power Query package this server leaves
            # alone; the copy here is a plain table of the same data.
            clone.tableType = None
            for column in clone.tableColumns:
                column.queryTableFieldId = None
        target.add_table(clone)
    return renamed


def _copy_formulas(workbook: Workbook, target: Worksheet, refs: SheetCopyRefs) -> None:
    names = workbook.sheetnames
    if isinstance(target._cells, LazyCells):
        lazy_lines.rewrite_formulas(target._cells, target.title, refs, names, check_all=True)
    for cell in parsed_cells(target):
        value = cell.value
        if isinstance(value, ArrayFormula):
            cell.value = ArrayFormula(
                value.ref, storable_formula(refs.formula(str(value.text), target.title), names)
            )
        elif cell.data_type == "f" and isinstance(value, str):
            cell.value = storable_formula(refs.formula(value, target.title), names)
    for table in target.tables.values():
        for column in table.tableColumns:
            for formula in (column.calculatedColumnFormula, column.totalsRowFormula):
                if formula is not None and formula.attr_text:
                    operand = refs.operand(formula.attr_text, target.title)
                    formula.attr_text = storable_operand(operand, names)


def _copy_rules(
    workbook: Workbook, source: Worksheet, target: Worksheet, refs: SheetCopyRefs
) -> None:
    names = workbook.sheetnames
    for validation in source.data_validations.dataValidation:
        clone = deepcopy(validation)
        for field in ("formula1", "formula2"):
            operand = getattr(clone, field)
            if operand:
                setattr(clone, field, storable_operand(refs.operand(operand, target.title), names))
        target.add_data_validation(clone)
    for entry in source.conditional_formatting:
        for rule in entry.rules:
            clone = deepcopy(rule)
            clone.formula = [
                storable_operand(refs.operand(f, target.title), names) for f in rule.formula
            ]
            for point in rule_points(clone):
                point.val = storable_operand(refs.operand(str(point.val), target.title), names)
            target.conditional_formatting.add(str(entry.sqref), clone)


def _copy_extensions(
    workbook: Workbook, source: Worksheet, target: Worksheet, refs: SheetCopyRefs
) -> None:
    """Sparklines and the Excel 2010 half of conditional formats. The copy declares the prefixes
    of the original's XML, which the shapes and parts copied later rely on."""
    state = state_of(workbook)
    package = state.sheets.get(source)
    if package is None:
        return
    found, rules = extensions.copied(
        package.extensions,
        package.rule_extensions,
        lambda text: refs.operand(text, target.title),
    )
    copy = state.sheet(target)
    copy.namespaces = dict(package.namespaces)
    copy.drawing_namespaces = dict(package.drawing_namespaces)
    copy.vml_namespaces = dict(package.vml_namespaces)
    copy.extensions.update(found)
    copy.rule_extensions.update(rules)


def _copy_names(
    workbook: Workbook, source: Worksheet, target: Worksheet, refs: SheetCopyRefs
) -> None:
    for name, defined in source.defined_names.items():
        clone = copy(defined)
        clone.attr_text = storable_operand(
            refs.operand(defined.attr_text or "", target.title), workbook.sheetnames
        )
        target.defined_names[name] = clone


def _copy_sheet_settings(source: Worksheet, target: Worksheet) -> None:
    """What openpyxl's own worksheet copy leaves out."""
    target.views = deepcopy(source.views)
    for view in target.views.sheetView:
        view.tabSelected = False
    target.sheet_properties.codeName = None
    target.auto_filter = copy(source.auto_filter)
    target.protection = copy(source.protection)
    target.HeaderFooter = deepcopy(source.HeaderFooter)
    target.row_breaks = deepcopy(source.row_breaks)
    target.col_breaks = deepcopy(source.col_breaks)
    target.print_area = source.print_area
    target.print_title_rows = source.print_title_rows
    target.print_title_cols = source.print_title_cols


def _copy_drawings(
    workbook: Workbook, source: Worksheet, target: Worksheet, refs: SheetCopyRefs
) -> None:
    def copied(text: str) -> str:
        moved = refs.operand(text, target.title)
        return text if moved == text else storable_operand(moved, workbook.sheetnames)

    state = state_of(workbook)
    for position, chart in state.sheet(source).drawing.items():
        if isinstance(chart, str):
            continue
        clone = deepcopy(chart)
        for plot in clone._charts:
            for reference in chart_references(plot):
                reference.f = copied(str(reference.f))
        charts.rewrite_references(clone, copied)
        target.add_chart(clone)
        state.sheet(target).place(clone, position)
    chartex.copy(source, target, refs)
    copy_shapes(workbook, source, target, refs, copied)


def _copy_pivots(source: Worksheet, target: Worksheet) -> None:
    """Copies share the source's data cache, as in Excel."""
    for pivot in source._pivots:
        target.add_pivot(deepcopy(pivot, {id(pivot.cache): pivot.cache}))
