"""Keeping the column names of tables the same as the text of their header cells.

A file where the two differ does not open in Excel without a repair. Excel renames the column
when its header cell changes, so every edit ends with the same step here, whichever tool made it.
"""

import datetime as dt
import re
from dataclasses import dataclass, replace
from typing import cast

from openpyxl.cell import Cell
from openpyxl.utils.datetime import to_excel
from openpyxl.utils.escape import unescape
from openpyxl.workbook import Workbook
from openpyxl.worksheet.table import Table
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.textformat import format_number
from excel_mcp.calc.values import FormulaError, UncalculableError
from excel_mcp.errors import InvalidArgumentError
from excel_mcp.lazy_workbook import LazyCells
from excel_mcp.operations.cells import store_value
from excel_mcp.operations.slicer_index import caches
from excel_mcp.operations.workbook_rewrite import rewrite_references
from excel_mcp.package import Part, state_of
from excel_mcp.refs import cell_name, parse_range
from excel_mcp.rewrite import ReferenceRewriter, within_limit
from excel_mcp.structured import parse_structured
from excel_mcp.values import plain_value
from excel_mcp.workspace import worksheets
from excel_mcp.xml_text import attribute

_MAX_HEADER = 255
_SOURCE_NAME = re.compile(r'\bsourceName="[^"]*"')


@dataclass
class _ColumnRenames(ReferenceRewriter):
    """Structured references to renamed columns name them as they are now."""

    columns: dict[str, dict[str, str]]
    """By lower-case table name, the name each column has now by its old one in lower case."""

    def formula(self, formula: str, host: str) -> str:
        folded = formula.casefold()
        if not any(f"{table}[" in folded for table in self.columns):
            return formula
        return within_limit(super().formula(formula, host), formula)

    def reference(self, text: str, host: str) -> str:
        found = parse_structured(text)
        if found is None or found.table is None or found.first is None:
            return text
        renamed = self.columns.get(found.table.casefold())
        if renamed is None:
            return text
        found = found.among(renamed)
        assert found.first is not None
        first = renamed.get(found.first.casefold(), found.first)
        last = found.last and renamed.get(found.last.casefold(), found.last)
        if (first, last) == (found.first, found.last):
            return text
        return replace(found, first=first, last=last).long_form(text.partition("[")[0])


def rename_changed_columns(workbook: Workbook) -> None:
    """Rename the table columns whose header cells were changed, and what refers to them."""
    renames: dict[str, dict[str, str]] = {}
    for sheet in worksheets(workbook):
        for table in sheet.tables.values():
            if _header_is_known(sheet, table) and (renamed := _rename_columns(sheet, table)):
                renames[table.displayName.casefold()] = renamed
    if renames:
        rewrite_references(workbook, _ColumnRenames(renames))
        _rename_slicer_sources(workbook)


def _header_is_known(sheet: Worksheet, table: Table) -> bool:
    """Whether the table has a header row, in rows that this edit read: it changed no others."""
    if table.headerRowCount == 0:
        return False
    row = parse_range(table.ref).min_row
    return not isinstance(sheet._cells, LazyCells) or sheet._cells.is_loaded(row)


def _rename_columns(sheet: Worksheet, table: Table) -> dict[str, str]:
    """Make each column's name and header text the same: what each is called now by its old name,
    or nothing if they were the same."""
    area = parse_range(table.ref)
    columns = [
        (column, column.name, cast(Cell, sheet.cell(area.min_row, position)))
        for position, column in enumerate(table.tableColumns, start=area.min_col)
    ]
    if all(_shows(cell, name) for _, name, cell in columns):
        return {}
    renamed: dict[str, str] = {}
    names = _FreeNames()
    for number, (column, old, cell) in enumerate(columns, start=1):
        text = old if _shows(cell, old) else _header_text(sheet, table, cell)
        name = names.take(text or f"Column{number}")
        column.name = name
        renamed[old.casefold()] = name
        if not _shows(cell, name):
            store_value(cell, name)
    return renamed


def _shows(cell: Cell, name: str) -> bool:
    value = plain_value(cell.value)
    return cell.data_type != "f" and isinstance(value, str) and unescape(value) == name


def _header_text(sheet: Worksheet, table: Table, cell: Cell) -> str:
    """The text Excel makes of what is put in a header cell: what the cell shows."""
    value = plain_value(cell.value)
    where = f"{sheet.title}!{cell_name(cell.row, cell.column)}"
    if cell.data_type == "f":
        raise InvalidArgumentError(
            f"{where} is a header of table {table.displayName!r}, which holds text and no formula."
        )
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, dt.datetime | dt.date | dt.time | dt.timedelta):
        value = to_excel(value)
    if isinstance(value, int | float):
        try:
            return format_number(value, cell.number_format)
        except (FormulaError, UncalculableError):
            return str(value)
    text = str(value or "")
    if len(text) > _MAX_HEADER:
        raise InvalidArgumentError(
            f"{where} is a header of table {table.displayName!r}, which holds at most "
            f"{_MAX_HEADER} characters."
        )
    return text


class _FreeNames:
    """Names for the columns of a table from left to right: one that is taken gets a number."""

    def __init__(self) -> None:
        self._taken: set[str] = set()
        self._next: dict[str, int] = {}

    def take(self, name: str) -> str:
        free = name
        while free.casefold() in self._taken:
            number = self._next.get(name.casefold(), 2)
            self._next[name.casefold()] = number + 1
            free = f"{name[: _MAX_HEADER - len(str(number))]}{number}"
        self._taken.add(free.casefold())
        return free


def _rename_slicer_sources(workbook: Workbook) -> None:
    tables = {number: table for table, number in state_of(workbook).table_ids.items()}
    for link, info in caches(workbook).values():
        if info.table_id not in tables:
            continue
        for column in tables[info.table_id].tableColumns:
            if column.id == info.column and column.name != info.field:
                part = cast(Part, link.target)
                source = f"sourceName={attribute(column.name)}"
                text = _SOURCE_NAME.sub(lambda _, new=source: new, part.data.decode(), count=1)
                part.data = text.encode()
