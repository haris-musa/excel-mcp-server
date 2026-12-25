"""Worksheet management and structure: create, rename, copy, delete, insert and delete lines."""

from openpyxl.chartsheet import Chartsheet
from openpyxl.utils.cell import get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations.pivot_index import workbook_pivots
from excel_mcp.operations.sheet_refs import SheetRenameRefs
from excel_mcp.operations.workbook_rewrite import (
    gated_operand,
    rewrite_charts,
    rewrite_formulas,
    rewrite_names,
    rewrite_rules,
)
from excel_mcp.package.guards import check_sheet_removal
from excel_mcp.package.lines import Axis
from excel_mcp.package.references import rewrite_formulas as rewrite_preserved
from excel_mcp.workspace import get_sheet

_INVALID_NAME_CHARACTERS = set("[]:*?/\\")


def validate_sheet_name(name: str, existing: list[str]) -> None:
    if not name.strip() or len(name) > 31:
        raise InvalidArgumentError("Sheet names must be 1 to 31 characters long.")
    if _INVALID_NAME_CHARACTERS & set(name):
        raise InvalidArgumentError("Sheet names cannot contain any of [ ] : * ? / \\.")
    if name.startswith("'") or name.endswith("'"):
        raise InvalidArgumentError("Sheet names cannot start or end with an apostrophe.")
    if name.casefold() == "history":
        raise InvalidArgumentError(
            "'History' is a reserved sheet name Excel uses for change tracking; "
            "choose another name."
        )
    if name.casefold() in (other.casefold() for other in existing):
        raise InvalidArgumentError(f"A sheet named {name!r} already exists.")


def create_sheet(workbook: Workbook, name: str, position: int | None) -> Worksheet:
    validate_sheet_name(name, workbook.sheetnames)
    index = None if position is None else position - 1
    return workbook.create_sheet(name, index)


def rename_sheet(workbook: Workbook, name: str, new_name: str) -> None:
    sheet = get_sheet(workbook, name)
    # The sheet itself is not a conflict: Excel allows a case-only rename.
    others = [other for other in workbook.sheetnames if other != sheet.title]
    validate_sheet_name(new_name, others)
    old_name = sheet.title
    if new_name != old_name and new_name.casefold() == old_name.casefold():
        # openpyxl treats the sheet's own name as a duplicate and would append
        # a number ("DATA1"), so a case-only rename goes through a spare name.
        taken = {other.casefold() for other in workbook.sheetnames}
        spare = next(
            candidate
            for number in range(1, 100)
            if (candidate := f"{old_name[: 31 - len(str(number)) - 1]}~{number}").casefold()
            not in taken
        )
        sheet.title = spare
    sheet.title = new_name
    refs = SheetRenameRefs(old_name, new_name)
    names = workbook.sheetnames
    rewrite_formulas(workbook, refs, names)
    rewrite_names(workbook, refs, names)
    rewrite_rules(workbook, refs, names)
    rewrite_charts(workbook, refs, names)
    rewrite_preserved(workbook, lambda text, host: gated_operand(text, host, refs, names))
    for pivot in workbook_pivots(workbook):
        source = pivot.cache.cacheSource.worksheetSource
        if source is not None and (source.sheet or "").casefold() == old_name.casefold():
            source.sheet = new_name


def delete_sheet(workbook: Workbook, name: str) -> None:
    if name in workbook.sheetnames and isinstance(workbook[name], Chartsheet):
        workbook.remove(workbook[name])
        return
    sheet = get_sheet(workbook, name)
    visible = [other for other in workbook.worksheets if other.sheet_state == "visible"]
    if visible == [sheet]:
        raise InvalidArgumentError("A workbook must keep at least one visible worksheet.")
    check_sheet_removal(sheet)
    workbook.remove(sheet)


def line_span(axis: Axis, start: int, count: int) -> str:
    """The rows or columns from ``start``, like ``3:5`` or ``C:E``."""
    if axis == "rows":
        return f"{start}:{start + count - 1}"
    return f"{get_column_letter(start)}:{get_column_letter(start + count - 1)}"
