"""Writing a worksheet range as CSV."""

import csv
import datetime as dt
import io
import re
from typing import NamedTuple

from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.datetime import WINDOWS_EPOCH, to_excel

from excel_mcp.calc.dateparts import date_system
from excel_mcp.calc.textformat import format_number, format_text
from excel_mcp.calc.values import FormulaError, UncalculableError
from excel_mcp.errors import InvalidArgumentError, LimitExceededError
from excel_mcp.operations.calculated import read_calculated
from excel_mcp.operations.csv_format import DELIMITER_CHARACTERS, FORMULA_STARTS, Encoding
from excel_mcp.refs import CellRange, cell_name, parse_range
from excel_mcp.text_budget import CHARS_PER_CELL, TextBudget
from excel_mcp.values import CellValue
from excel_mcp.workspace import Workspace, get_streamed_sheet

_EXCEL_PRECISION = 15
_EXCEL_HASHES = 255  # Excel's Save As CSV writes a cell it cannot show as 255 #s, at any width
# A number as a format shows it, signed: nothing after the sign that a spreadsheet could read
# as part of a formula, except the sign of an exponent.
_SIGNED_NUMBER = re.compile(r"[+-](?:[^=+\-*/^&<>()|!@:;\"\t\r\n]|(?<=\d)E[+-](?=\d))*")


class CsvFile(NamedTuple):
    content: bytes
    range: str
    uncalculated: dict[str, str] | None


def export_csv(
    workspace: Workspace,
    path: str,
    sheet: str,
    ref: str | None,
    *,
    formatted: bool,
    delimiter: str,
    encoding: Encoding,
    escape_formulas: bool,
    max_cells: int,
) -> CsvFile:
    """Render a range's values (formula results included) as CSV with CRLF line ends."""
    errors: set[str] = set()
    dates: set[str] = set()
    data = read_calculated(
        workspace,
        path,
        sheet,
        ref,
        max_cells,
        errors if formatted else None,
        dates if formatted else None,
    )
    if data.next_range:
        raise LimitExceededError(
            f"The range has more than {max_cells:,} cells or {max_cells * CHARS_PER_CELL:,} "
            "characters of text, the limit per call. Export a smaller range or raise --max-cells."
        )
    budget = TextBudget(
        max_cells,
        "The range as displayed has more than {limit} characters of text, the limit per call. "
        "Export a smaller range or raise --max-cells.",
    )
    area = parse_range(data.range)
    formats, epoch = _formats(workspace, path, sheet, area) if formatted else (None, WINDOWS_EPOCH)
    buffer = io.StringIO(newline="")
    writer = csv.writer(buffer, delimiter=DELIMITER_CHARACTERS[delimiter], lineterminator="\r\n")
    with date_system(epoch):
        for row in range(area.rows):
            line = data.values[row] if row < len(data.values) else []
            fields: list[str] = []
            for column in range(area.cols):
                value = line[column] if column < len(line) else None
                number_format = formats[row][column] if formats else None
                where = cell_name(area.min_row + row, area.min_col + column)
                try:
                    fields.append(
                        _field(
                            value,
                            number_format,
                            escape_formulas,
                            epoch=epoch,
                            is_error=where in errors,
                            is_date=where in dates,
                        )
                    )
                    budget.spend(len(fields[-1]))
                except UncalculableError as reason:
                    raise InvalidArgumentError(
                        f"{where} cannot be written as displayed ({reason}). "
                        "Use formatted=false for its raw value."
                    ) from None
            writer.writerow(fields)
    try:
        content = buffer.getvalue().encode(encoding)
    except UnicodeEncodeError:
        raise InvalidArgumentError(
            f"The data has characters that {encoding} cannot hold. Use 'utf-8'."
        ) from None
    return CsvFile(content, data.range, data.uncalculated)


def _formats(
    workspace: Workspace, path: str, sheet: str, area: CellRange
) -> tuple[list[list[str]], dt.datetime]:
    with workspace.stream(path, data_only=True) as workbook:
        epoch = workbook.epoch
        rows = get_streamed_sheet(workbook, sheet).iter_rows(
            min_row=area.min_row, max_row=area.max_row, min_col=area.min_col, max_col=area.max_col
        )
        grid = [[cell.number_format or "General" for cell in row] for row in rows]
    # A sheet's stored rows can end early; the cells after them have no format of their own.
    grid += [["General"] * area.cols for _ in range(area.rows - len(grid))]
    return [row + ["General"] * (area.cols - len(row)) for row in grid], epoch


def _field(
    value: CellValue,
    number_format: str | None,
    escape_formulas: bool,
    *,
    epoch: dt.datetime = WINDOWS_EPOCH,
    is_error: bool = False,
    is_date: bool = False,
) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, str):
        if not is_error and number_format:
            if is_date and (date := _shown_date(value, number_format, epoch)) is not None:
                return _escaped(date, escape_formulas)
            shown = _shown_text(value, number_format)
        else:
            shown = value
        return "'" + shown if escape_formulas and shown.startswith(FORMULA_STARTS) else shown
    if number_format:
        number = float(value)
        if is_date:
            number /= 86400  # openpyxl read the cell as a duration, which comes out in seconds
        return _escaped(_shown(number, number_format), escape_formulas)
    return str(value) if isinstance(value, int) else f"{value:.{_EXCEL_PRECISION}g}"


def _escaped(shown: str, escape_formulas: bool) -> str:
    """A number as its format shows it, prefixed if text in the format makes it start like a
    formula (the format "=1+1" shows any number as =1+1); signed numbers stay as they are."""
    formula_like = shown.startswith(FORMULA_STARTS) and not _SIGNED_NUMBER.fullmatch(shown)
    return "'" + shown if escape_formulas and formula_like else shown


def _shown_text(text: str, number_format: str) -> str:
    """Text as the text section of its format shows it."""
    try:
        return format_text(text, number_format)
    except FormulaError:  # a format Excel cannot read shows the text as it is
        return text


def _shown_date(text: str, number_format: str, epoch: dt.datetime) -> str | None:
    """A date or time read as ISO text, formatted; None if the format is not a date format."""
    if not is_date_format(number_format):
        return None
    for parse in (dt.datetime.fromisoformat, dt.time.fromisoformat):
        try:
            return _shown(to_excel(parse(text), epoch), number_format)
        except ValueError:
            continue
    return None


def _shown(number: float, number_format: str) -> str:
    try:
        return format_number(number, number_format)
    except FormulaError:  # a number the format cannot show, such as a negative date
        return "#" * _EXCEL_HASHES
