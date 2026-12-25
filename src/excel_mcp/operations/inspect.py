"""Read-only descriptions of workbooks, sheets and folders."""

from pathlib import Path
from typing import Literal, cast

from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel

from excel_mcp.operations.cells import described_used_range, streamed_used_range
from excel_mcp.operations.chart_index import list_charts
from excel_mcp.operations.chart_info import ChartInfo
from excel_mcp.operations.conditional_x14 import extended_rules
from excel_mcp.operations.hyperlinks import LinkInfo, list_links
from excel_mcp.operations.images import ImageInfo, list_images
from excel_mcp.operations.layout import hidden_lines
from excel_mcp.operations.names import DefinedNameInfo, list_defined_names
from excel_mcp.operations.notes import NoteInfo, list_notes
from excel_mcp.operations.pivot_index import PivotInfo, list_pivots
from excel_mcp.operations.sheet_counts import ObjectCounts
from excel_mcp.operations.sheet_view import ViewInfo, read_view
from excel_mcp.operations.slicer_manage import SlicerInfo, list_slicers
from excel_mcp.operations.sparkline_style import SparklineInfo
from excel_mcp.operations.sparklines import list_sparklines
from excel_mcp.operations.workbook_settings import (
    CalculationInfo,
    PropertiesInfo,
    read_calculation,
    read_properties,
    structure_protected,
)
from excel_mcp.paths import BINARY_SUFFIXES, EXCEL_SUFFIXES
from excel_mcp.workspace import streamed_worksheets
from excel_mcp.xlfn import display_operand
from excel_mcp.xlsb.workbook import BinaryWorkbook

MAX_LISTED = 200
_VISIBILITY: dict[str, Literal["visible", "hidden", "very_hidden"]] = {
    "visible": "visible",
    "hidden": "hidden",
    "veryHidden": "very_hidden",
}


class SheetSummary(BaseModel):
    name: str
    used_range: str
    visibility: Literal["visible", "hidden", "very_hidden"] = "visible"
    active: bool = False
    objects: ObjectCounts = ObjectCounts()


class WorkbookInfo(BaseModel):
    sheets: list[SheetSummary]
    chart_sheets: list[str] = []
    defined_names: list[DefinedNameInfo] = []
    has_vba: bool = False
    doc_properties: PropertiesInfo = PropertiesInfo()
    calculation: CalculationInfo = CalculationInfo()
    structure_protected: bool = False
    note: str | None = None


class DataValidationInfo(BaseModel):
    range: str
    type: str | None = None
    operator: str | None = None
    formula1: str | None = None
    formula2: str | None = None


class ConditionalFormatInfo(BaseModel):
    range: str
    type: str


def list_conditional_formats(sheet: Worksheet) -> list[ConditionalFormatInfo]:
    rules = [
        ConditionalFormatInfo(range=str(entry.sqref), type=rule.type)
        for entry in sheet.conditional_formatting
        for rule in entry.rules
    ]
    return rules + [ConditionalFormatInfo(range=r, type=t) for r, t in extended_rules(sheet)]


class TableInfo(BaseModel):
    name: str
    range: str


class ColumnWidth(BaseModel):
    column: str
    width: float


class SheetDetails(BaseModel):
    used_range: str
    freeze_panes: str | None = None
    auto_filter: str | None = None
    merged_ranges: list[str] = []
    notes: list[NoteInfo] = []
    tables: list[TableInfo] = []
    charts: list[ChartInfo] = []
    pivot_tables: list[PivotInfo] = []
    slicers: list[SlicerInfo] = []
    data_validations: list[DataValidationInfo] = []
    conditional_formats: list[ConditionalFormatInfo] = []
    sparklines: list[SparklineInfo] = []
    column_widths_chars: list[ColumnWidth] = []
    hidden_rows: list[str] = []
    hidden_columns: list[str] = []
    images: list[ImageInfo] = []
    hyperlinks: list[LinkInfo] = []
    print_area: str | None = None
    protected: bool = False
    view: ViewInfo = ViewInfo()
    more: dict[str, int] = {}
    """Entries left out of the lists that hold more than `MAX_LISTED`, by list name."""


def describe_workbook(
    workbook: Workbook, has_vba: bool, company: str, objects: dict[str, ObjectCounts]
) -> WorkbookInfo:
    """Summarize a streamed workbook: each sheet costs one pass over its cells."""
    return WorkbookInfo(
        sheets=[
            SheetSummary(
                name=sheet.title,
                used_range=str(streamed_used_range(sheet)),
                visibility=_VISIBILITY[sheet.sheet_state],
                active=workbook.active is sheet,
                objects=objects.get(sheet.title, ObjectCounts()),
            )
            for sheet in streamed_worksheets(workbook)
        ],
        chart_sheets=[sheet.title for sheet in workbook.chartsheets],
        defined_names=list_defined_names(workbook),
        has_vba=has_vba,
        doc_properties=read_properties(workbook, company),
        calculation=read_calculation(workbook),
        structure_protected=structure_protected(workbook),
        note=_binary_note(workbook) if isinstance(workbook, BinaryWorkbook) else None,
    )


def _binary_note(workbook: BinaryWorkbook) -> str:
    """What the description of an .xlsb workbook leaves out, so that nobody takes it as absent."""
    note = "Binary workbook, read-only here: formula cells show their saved results."
    if workbook.partly_calculated:
        note += " It was saved before Excel finished calculating, so they may be out of date."
    if workbook.unlisted_names:
        note += f" Defined names not listed: {workbook.unlisted_names}."
    return note


def describe_sheet(sheet: Worksheet) -> SheetDetails:
    details = _details(sheet)
    for name in SheetDetails.model_fields:
        listed = getattr(details, name)
        if isinstance(listed, list) and len(listed) > MAX_LISTED:
            details.more[name] = len(listed) - MAX_LISTED
            setattr(details, name, listed[:MAX_LISTED])
    return details


def _details(sheet: Worksheet) -> SheetDetails:
    return SheetDetails(
        used_range=str(described_used_range(sheet)),
        freeze_panes=sheet.freeze_panes,
        auto_filter=sheet.auto_filter.ref,
        merged_ranges=sorted(str(merged) for merged in sheet.merged_cells.ranges),
        notes=list_notes(sheet),
        tables=[TableInfo(name=name, range=ref) for name, ref in sheet.tables.items()],
        charts=list_charts(sheet),
        pivot_tables=list_pivots(sheet),
        slicers=list_slicers(cast(Workbook, sheet.parent), sheet),
        data_validations=[
            DataValidationInfo(
                range=str(rule.sqref),
                type=rule.type,
                operator=rule.operator,
                formula1=display_operand(rule.formula1) if rule.formula1 else None,
                formula2=display_operand(rule.formula2) if rule.formula2 else None,
            )
            for rule in sheet.data_validations.dataValidation
        ],
        conditional_formats=list_conditional_formats(sheet),
        sparklines=list_sparklines(sheet),
        column_widths_chars=[
            ColumnWidth(column=letter, width=dimension.width)
            for letter, dimension in sorted(sheet.column_dimensions.items())
            if dimension.customWidth
        ],
        hidden_rows=hidden_lines(sheet, "rows"),
        hidden_columns=hidden_lines(sheet, "columns"),
        images=list_images(sheet),
        hyperlinks=list_links(sheet),
        print_area=sheet.print_area or None,
        protected=bool(sheet.protection.sheet),
        view=read_view(sheet),
    )


def list_workbooks(directory: Path, recursive: bool, limit: int) -> list[Path]:
    pattern = "**/*" if recursive else "*"
    found = (
        path
        for path in directory.glob(pattern)
        if path.suffix.lower() in EXCEL_SUFFIXES | BINARY_SUFFIXES
        and path.is_file()
        and not path.name.startswith(("~$", ".~"))
    )
    return sorted(found)[:limit]
