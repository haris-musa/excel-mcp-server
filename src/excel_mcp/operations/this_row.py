"""Storing references to the row a formula is in (``[@Price]``) as files hold them."""

from collections.abc import Mapping
from collections.abc import Set as AbstractSet

from openpyxl.formula.tokenizer import Token
from openpyxl.workbook import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_mcp.formula_tokens import FormulaTokenizer
from excel_mcp.formulas import storable_formula
from excel_mcp.lazy_workbook import held_cells
from excel_mcp.refs import parse_range
from excel_mcp.rewrite import within_limit
from excel_mcp.structured import parse_structured
from excel_mcp.workspace import worksheets


def store_this_row_references(workbook: Workbook) -> None:
    """Write out each ``[@Price]``, which Excel shows but reads from a file as #REF!."""
    columns = {
        table.displayName.casefold(): {column.name.casefold() for column in table.tableColumns}
        for sheet in worksheets(workbook)
        for table in sheet.tables.values()
    }
    if not columns:
        return
    names = workbook.sheetnames
    for sheet in worksheets(workbook):
        tables = [(parse_range(table.ref), table.displayName) for table in sheet.tables.values()]
        for cell in held_cells(sheet).values():
            value = cell.value
            formula = value.text if isinstance(value, ArrayFormula) else value
            if cell.data_type != "f" or "[@" not in str(formula):
                continue
            around = (name for area, name in tables if area.contains(cell.row, cell.column))
            stored = _written_out(str(formula), next(around, None), columns)
            if stored == formula:
                continue
            stored = storable_formula(within_limit(stored, str(formula)), names)
            if isinstance(value, ArrayFormula):
                value.text = stored
            else:
                cell.value = stored


def _written_out(formula: str, around: str | None, columns: Mapping[str, AbstractSet[str]]) -> str:
    """The formula with its shorthand in the long form; ``around`` is the table it is in."""
    tokenizer = FormulaTokenizer(formula)
    for token in tokenizer.items:
        if token.type != Token.OPERAND or token.subtype != Token.RANGE:
            continue
        found = parse_structured(token.value)
        if found is None or not found.shorthand:
            continue
        table = found.table or around
        if table is not None and table.casefold() in columns:
            token.value = found.among(columns[table.casefold()]).long_form(table)
    return tokenizer.render()
