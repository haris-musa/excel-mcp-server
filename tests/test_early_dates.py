"""Dates before 1900, which Excel has no serial number for, stay text in every tool."""

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from openpyxl.worksheet.worksheet import Worksheet

from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio

BOOK = {"path": "t.xlsx", "sheet": "Data"}
EARLY = ["1885-05-12", "1899-12-31", "1899-12-31T10:00:00"]


@pytest.fixture(params=[False, True], ids=["1900", "1904"])
def book(request: pytest.FixtureRequest, files: Path) -> Path:
    """An empty workbook in each of Excel's two date systems."""
    workbook = Workbook()
    workbook.worksheets[0].title = "Data"
    if request.param:
        workbook.epoch = CALENDAR_MAC_1904
    path = files / "t.xlsx"
    workbook.save(path)
    return path


def data(path: Path) -> Worksheet:
    return load_workbook(path)["Data"]


def stored(path: Path, cell: str) -> tuple[object, str, str]:
    found = data(path)[cell]
    return found.value, found.data_type, found.number_format


async def test_write_range(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="A1", rows=[EARLY])

    assert [stored(book, cell) for cell in ("A1", "B1", "C1")] == [
        (text, "s", "General") for text in EARLY
    ]
    assert (await call("read_range", **BOOK))["values"] == [EARLY]


async def test_writing_back_what_was_read_changes_nothing(call: ToolCall, book: Path) -> None:
    workbook = load_workbook(book)
    workbook["Data"].append(EARLY)
    workbook.save(book)

    rows = (await call("read_range", **BOOK))["values"]
    await call("write_range", **BOOK, at="A1", rows=rows)

    assert [cell.value for cell in data(book)[1]] == EARLY


async def test_replace_cells(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="A1", rows=[["born 1885-05-12"]])
    await call("replace_cells", path="t.xlsx", query="born ", replacement="")

    assert stored(book, "A1") == ("1885-05-12", "s", "General")


async def test_text_to_columns(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="A1", rows=[["Ann,1885-05-12"]])
    spec = {"operation": "text_to_columns", "delimiters": ["comma"]}
    await call("transform_range", **BOOK, range="A1", transform=spec)

    assert stored(book, "B1") == ("1885-05-12", "s", "General")


async def test_a_values_filter_finds_them(call: ToolCall, book: Path) -> None:
    rows = [["Born"], ["1885-05-12"], ["1899-12-31"], ["2026-01-02"]]
    await call("write_range", **BOOK, at="A1", rows=rows)
    column = {"column": "Born", "type": "values", "values": ["1885-05-12", "2026-01-02"]}
    layout = {"auto_filter": {"range": "A1:A4", "filters": [column]}}
    await call("set_sheet_layout", **BOOK, layout=layout)

    hidden = [row for row in range(2, 5) if data(book).row_dimensions[row].hidden]
    assert hidden == [3]


async def test_later_dates_are_still_dates(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="A1", rows=[["2026-01-31", "2026-01-31T09:30:00"]])

    sheet = data(book)
    assert sheet["A1"].is_date and sheet["B1"].is_date
    assert (await call("read_range", **BOOK))["values"] == [["2026-01-31", "2026-01-31T09:30:00"]]


async def test_the_first_date(call: ToolCall, files: Path) -> None:
    Workbook().save(files / "first.xlsx")
    target = {"path": "first.xlsx", "sheet": "Sheet"}
    await call("write_range", **target, at="A1", rows=[["1900-01-01"]])

    assert load_workbook(files / "first.xlsx")["Sheet"]["A1"].is_date
    assert (await call("read_range", **target))["values"] == [["1900-01-01"]]
