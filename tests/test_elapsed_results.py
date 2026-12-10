"""A formula shown as elapsed time ([h]:mm) counts as the same days as a constant does.

Column B holds constants and column C formulas with the same values and formats.
"""

import datetime as dt
from collections.abc import Callable, Coroutine
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio

Store = Callable[[], Coroutine[Any, Any, None]]

BOOK = {"path": "hours.xlsx", "sheet": "Data"}
SHIFTS = [("Ann", 8), ("Ann", 9), ("Bob", 12)]


def make_book(files: Path, rows: list[tuple[str, float, str]]) -> None:
    """Rows of a label, a number of days and its number format, below a header."""
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet.append(["Who", "Constant", "Formula", "Days"])
    for row, (label, days, number_format) in enumerate(rows, start=2):
        sheet.append([label, days, f"=D{row}", days])
        sheet.cell(row, 2).number_format = sheet.cell(row, 3).number_format = number_format
    workbook.save(files / "hours.xlsx")


def data(files: Path) -> Worksheet:
    return load_workbook(files / "hours.xlsx")["Data"]


@pytest.fixture(params=["stored", "not stored"])
def store(request: pytest.FixtureRequest, call: ToolCall) -> Store:
    """Any edit saves the formulas with their results; without one they are calculated."""

    async def run() -> None:
        if request.param == "stored":
            await call("write_range", **BOOK, at="H1", rows=[["note"]])

    return run


@pytest.mark.parametrize(
    ("days", "number_format"),
    [
        (24.5 / 24, "[h]:mm"),
        (0.25, "[h]:mm"),
        (-0.5, "[h]:mm"),
        (60.25, "[h]:mm"),  # as a date, day 60 is Excel's 29 February 1900
        (1.5, "[mm]:ss"),
        (1.5, "[ss]"),
        (0.25, "h:mm"),
    ],
)
async def test_paste_values_gives_days(
    call: ToolCall, files: Path, store: Store, days: float, number_format: str
) -> None:
    make_book(files, [("a", days, number_format)])
    await store()
    await call("copy_range", **BOOK, range="B2:C2", at="F2", paste="values")
    constant, formula = data(files)["F2"], data(files)["G2"]
    assert constant.value == formula.value == pytest.approx(days)
    assert constant.number_format == formula.number_format == "General"


async def test_paste_values_keeps_results_that_are_not_numbers(
    call: ToolCall, files: Path, store: Store
) -> None:
    make_book(files, [("a", 1, "[h]:mm")] * 3)
    workbook = load_workbook(files / "hours.xlsx")
    for row, formula in enumerate(["=1=1", '="x"', "=1/0"], start=2):
        workbook["Data"][f"C{row}"] = formula
    workbook.save(files / "hours.xlsx")
    await store()
    await call("copy_range", **BOOK, range="C2:C4", at="F2", paste="values")
    assert [data(files).cell(row, 6).value for row in (2, 3, 4)] == [True, "x", "#DIV/0!"]


@pytest.mark.parametrize("column", ["Constant", "Formula"])
async def test_filters_compare_days(call: ToolCall, files: Path, store: Store, column: str) -> None:
    make_book(files, [(who, hours / 24, "[h]:mm") for who, hours in SHIFTS])
    await store()
    more_than_ten_hours = {
        "column": column,
        "type": "compare",
        "conditions": [{"operator": "greater_than", "value": 10 / 24}],
    }
    layout = {"auto_filter": {"range": "A1:D4", "filters": [more_than_ten_hours]}}
    await call("set_sheet_layout", **BOOK, layout=layout)
    sheet = data(files)
    assert [row for row in (2, 3, 4) if not sheet.row_dimensions[row].hidden] == [4]


@pytest.mark.parametrize("column", ["Constant", "Formula"])
async def test_pivot_tables_sum_days(
    call: ToolCall, files: Path, store: Store, column: str
) -> None:
    make_book(files, [(who, hours / 24, "[h]:mm") for who, hours in SHIFTS])
    await store()
    await call(
        "create_pivot_table",
        path="hours.xlsx",
        source="Data!A1:D4",
        sheet="Data",
        at="J1",
        row_fields=["Who"],
        value_fields=[{"field": column}],
    )
    assert [[cell.value for cell in row] for row in data(files)["J2:K4"]] == [
        ["Ann", dt.timedelta(hours=17)],
        ["Bob", dt.timedelta(hours=12)],
        ["Grand Total", dt.timedelta(hours=29)],
    ]


async def test_remove_duplicates_matches_a_formula_with_a_constant(
    call: ToolCall, files: Path, store: Store
) -> None:
    make_book(files, [("a", 1.5, "[h]:mm"), ("b", 1.5, "[h]:mm")])
    workbook = load_workbook(files / "hours.xlsx")
    workbook["Data"]["C2"] = 1.5
    workbook.save(files / "hours.xlsx")
    await store()
    changed = await call(
        "transform_range",
        **BOOK,
        range="A1:D3",
        transform={"operation": "remove_duplicates", "columns": ["Formula"]},
    )
    assert changed["note"] == "Removed 1 duplicate rows."


async def test_read_range_and_csv_give_a_formula_as_they_give_a_constant(
    call: ToolCall, files: Path, store: Store
) -> None:
    make_book(files, [("a", 24.5 / 24, "[h]:mm"), ("b", 60.25, "[h]:mm")])
    await store()
    read = await call("read_range", **BOOK, range="B2:C3")
    assert read["values"] == [[88200, 88200], [5205600, 5205600]]
    await call("export_csv", **BOOK, range="B2:C3", csv_path="out.csv", formatted=True)
    assert (files / "out.csv").read_text() == "24:30,24:30\n1446:00,1446:00\n"
