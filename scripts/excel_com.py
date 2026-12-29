"""Excel automation shared by the Windows fixture generators and argument probe."""

from pathlib import Path
from typing import Any

import win32com.client  # pyright: ignore[reportMissingImports]

ERROR_CODES = {
    -2146826281: "#DIV/0!",
    -2146826246: "#N/A",
    -2146826259: "#NAME?",
    -2146826288: "#NULL!",
    -2146826252: "#NUM!",
    -2146826265: "#REF!",
    -2146826273: "#VALUE!",
}
FORMULA_ERRORS = {**ERROR_CODES, -2146826238: "#CALC!"}


def start_excel() -> Any:
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    return excel


def check_repairs(temp: Path, before: set[Path]) -> None:
    created = set(temp.glob("error*.xml")) - before
    if created:
        for log in created:
            print(log.read_text(errors="replace"))
        raise SystemExit("Excel repaired the workbook; see the log above")
    print("no repair log")
