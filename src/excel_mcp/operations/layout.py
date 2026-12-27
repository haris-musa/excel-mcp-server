"""Sheet layout: sizes, hidden and grouped lines, panes, filters, tab color, visibility."""

from copy import copy
from typing import Annotated, Literal, cast

from openpyxl.utils.cell import column_index_from_string, get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import Field

from excel_mcp.errors import InvalidArgumentError
from excel_mcp.inputs import InputModel
from excel_mcp.operations.cells import stored_cells
from excel_mcp.operations.filters import AutoFilter, FormulaValues, apply_auto_filter
from excel_mcp.operations.formatting import parse_color
from excel_mcp.operations.print_setup import PrintSetup, apply_print_setup
from excel_mcp.operations.protection import Protection, apply_protection
from excel_mcp.operations.sheet_view import ViewOptions, apply_view, move_sheet
from excel_mcp.operations.spans import MAX_ROW_SPAN, parse_span, to_spans
from excel_mcp.package.lines import Axis
from excel_mcp.refs import MAX_COLUMN, MAX_ROW, parse_cell
from excel_mcp.text_budget import TextBudget

MIN_AUTOFIT_WIDTH = 8
MAX_AUTOFIT_WIDTH = 80
MAX_OUTLINE_LEVEL = 7


Width = Annotated[float, Field(gt=0, le=255)]
Height = Annotated[float, Field(gt=0, le=409)]


class LineAction(InputModel):
    span: str = Field(description="Rows '3' or '3:5'; columns 'B' or 'B:D'.")
    action: Literal["hide", "show", "group", "ungroup"] = Field(
        description="Group adds an outline level (max 7), ungroup removes one."
    )


class SheetLayout(InputModel):
    column_widths_chars: dict[str, Width] | None = Field(
        default=None, description="Column letter to width in characters, {'A': 20}."
    )
    row_heights_pt: dict[int, Height] | None = Field(
        default=None, description="Row number to height in points, {'1': 30}."
    )
    autofit_columns: list[str] | None = Field(
        default=None, description="Column letters sized to their text."
    )
    freeze_panes: str | None = Field(
        default=None, description="First unfrozen cell: 'A2' freezes row 1; 'A1' unfreezes."
    )
    auto_filter: AutoFilter | None = Field(
        default=None,
        description="Rows that fail the criteria are hidden.",
    )
    tab_color: str | None = Field(default=None, description="Hex.")
    rows: list[LineAction] | None = None
    columns: list[LineAction] | None = None
    visibility: Literal["visible", "hidden"] | None = Field(
        default=None, description="One sheet must stay visible."
    )
    print_setup: PrintSetup | None = None
    protection: Protection | None = None
    position: int | None = Field(default=None, ge=1, description="1-based tab position.")
    view: ViewOptions | None = None


def apply_layout(
    sheet: Worksheet, layout: SheetLayout, formula_values: FormulaValues, max_cells: int
) -> None:
    if layout.position is not None:
        move_sheet(sheet, layout.position)
    if layout.column_widths_chars or layout.autofit_columns or layout.columns:
        split_column_dimensions(sheet)
    for column, width in (layout.column_widths_chars or {}).items():
        sheet.column_dimensions[column_letter(column)].width = width
    for row, height in (layout.row_heights_pt or {}).items():
        if not 1 <= row <= MAX_ROW:
            raise InvalidArgumentError(f"Row {row} is outside 1 to {MAX_ROW}.")
        sheet.row_dimensions[row].height = height
    if layout.autofit_columns:
        fitted = estimate_widths(
            sheet, [column_letter(c) for c in layout.autofit_columns], max_cells
        )
        for letter, width in fitted.items():
            sheet.column_dimensions[letter].width = width
    if layout.freeze_panes is not None:
        parse_cell(layout.freeze_panes)
        sheet.freeze_panes = layout.freeze_panes.upper()
    if layout.auto_filter is not None:
        apply_auto_filter(sheet, layout.auto_filter, formula_values, max_cells)
    if layout.tab_color is not None:
        sheet.sheet_properties.tabColor = parse_color(layout.tab_color)
    check_row_spans(layout.rows or [])
    for action in layout.rows or []:
        change_lines(sheet, "rows", action)
    for action in layout.columns or []:
        change_lines(sheet, "columns", action)
    if layout.print_setup is not None:
        apply_print_setup(sheet, layout.print_setup)
    if layout.visibility is not None:
        set_visibility(sheet, layout.visibility)
    if layout.protection is not None:
        apply_protection(sheet, layout.protection)
    if layout.view is not None:
        apply_view(sheet, layout.view)


def check_row_spans(actions: list[LineAction]) -> None:
    """Every row of a span gets an object, so the spans of one call share the span limit."""
    total = 0
    for action in actions:
        first, last = parse_span(action.span, "rows")
        total += last - first + 1
    if total > MAX_ROW_SPAN:
        raise InvalidArgumentError(f"One call can change at most {MAX_ROW_SPAN:,} rows.")


def split_column_dimensions(sheet: Worksheet) -> None:
    """Give every column of a multi-column definition its own, as openpyxl expects.

    Excel stores equal neighbouring columns as one definition; changing one of them
    separately would otherwise leave overlapping definitions that Excel rejects.
    """
    dimensions = sheet.column_dimensions
    for dimension in list(dimensions.values()):
        if dimension.min and dimension.max and dimension.max > dimension.min:
            for index in range(dimension.min, dimension.max + 1):
                piece = copy(dimension)
                piece.index = get_column_letter(index)
                piece.min = piece.max = index
                dimensions[piece.index] = piece


def change_lines(sheet: Worksheet, axis: Axis, change: LineAction) -> None:
    first, last = parse_span(change.span, axis)
    for index in range(first, last + 1):
        dimension = (
            sheet.row_dimensions[index]
            if axis == "rows"
            else sheet.column_dimensions[get_column_letter(index)]
        )
        if change.action in ("hide", "show"):
            dimension.hidden = change.action == "hide"
        else:
            step = 1 if change.action == "group" else -1
            level = (dimension.outlineLevel or 0) + step
            dimension.outlineLevel = min(max(level, 0), MAX_OUTLINE_LEVEL)
    if axis == "rows":
        levels = (row.outlineLevel or 0 for row in sheet.row_dimensions.values())
        sheet.sheet_format.outlineLevelRow = max(levels, default=0)


def set_visibility(sheet: Worksheet, visibility: Literal["visible", "hidden"]) -> None:
    if visibility == "visible":
        sheet.sheet_state = "visible"
        return
    if sheet.sheet_state != "visible":
        return
    workbook = cast(Workbook, sheet.parent)
    others = [other for other in workbook.worksheets if other is not sheet]
    shown = [other for other in others if other.sheet_state == "visible"]
    if not shown:
        raise InvalidArgumentError("A workbook must keep at least one visible worksheet.")
    sheet.sheet_state = "hidden"
    if workbook.active is sheet:
        workbook.active = shown[0]
    sheet.sheet_view.tabSelected = False
    shown[0].sheet_view.tabSelected = True


def hidden_lines(sheet: Worksheet, axis: Axis) -> list[str]:
    if axis == "rows":
        indices = {index for index, row in dict.items(sheet.row_dimensions) if row.hidden}
    else:
        indices = set()
        for column in sheet.column_dimensions.values():
            if column.hidden:
                first = column.min or column_index_from_string(column.index)
                indices.update(range(first, (column.max or first) + 1))
    return to_spans(indices, axis)


def column_letter(column: str) -> str:
    try:
        index = column_index_from_string(column.strip().upper())
    except ValueError:
        raise InvalidArgumentError(
            f"Invalid column {column!r}. Use a letter such as 'B'."
        ) from None
    if index > MAX_COLUMN:
        raise InvalidArgumentError(
            f"Column {column.strip().upper()} is past {get_column_letter(MAX_COLUMN)}, "
            "the last column."
        )
    return get_column_letter(index)


def estimate_widths(sheet: Worksheet, letters: list[str], max_cells: int) -> dict[str, float]:
    """Approximate fitting widths from the longest text line in each column, in one pass over the
    cells however many columns are asked for."""
    budget = TextBudget(
        max_cells,
        "Fitting columns would read more than {limit} characters of text. Fit fewer columns, "
        "or raise --max-cells.",
    )
    wanted = {column_index_from_string(letter): letter for letter in letters}
    longest = dict.fromkeys(wanted, 0)
    for cell in stored_cells(sheet):
        if cell.column in wanted:
            text = str(cell.value)
            budget.spend(len(text))
            lines = max(map(len, text.splitlines()), default=0)
            longest[cell.column] = max(longest[cell.column], lines)
    return {
        letter: min(max(longest[index] + 2, MIN_AUTOFIT_WIDTH), MAX_AUTOFIT_WIDTH)
        for index, letter in wanted.items()
    }
