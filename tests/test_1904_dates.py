"""Workbooks with the 1904 date system. Expected results are what Excel gave for the same cells."""

import datetime as dt
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904, WINDOWS_EPOCH, to_excel
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.operations.pivot_index import sheet_pivots
from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio

BOOK = {"path": "t.xlsx", "sheet": "Data"}
DAY = 43830  # 1 January 2024


@pytest.fixture
def book(files: Path) -> Path:
    workbook = Workbook()
    workbook.epoch = CALENDAR_MAC_1904
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet.append(["Day", "Amount", "Time"])
    for day in (1, 2, 3):
        sheet.append([dt.datetime(2024, 1, day), day, dt.time(6 * day)])
    path = files / "t.xlsx"
    workbook.save(path)
    return path


def data(path: Path, sheet: str = "Data") -> Worksheet:
    return load_workbook(path)[sheet]


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=A2+0", DAY),
        ("=MAX(A2:A4)", DAY + 2),
        ("=YEAR(A2)", 2024),
        ("=YEAR(0)", 1904),
        ("=DAY(0)", 1),
        ("=YEAR(2957003)", 9999),
        ("=YEAR(2957004)", "#NUM!"),
        ("=HOUR(2957004)", "#NUM!"),
        ("=DAYS(2957004,0)", "#NUM!"),
        ("=WEEKDAY(0)", 6),
        ("=WEEKDAY(A2,2)", 1),
        ("=DATE(2024,1,2)", DAY + 1),
        ("=DATE(4,1,1)", 0),
        ("=DATE(1903,12,31)", "#NUM!"),
        ("=EDATE(A2,1)", DAY + 31),
        ("=EOMONTH(0,0)", 30),
        ("=WORKDAY(A2,3)", DAY + 3),
        ("=WEEKNUM(0)", 1),
        ('=DATEVALUE("2024-01-02")', DAY + 1),
        ('=DATEVALUE("1904-01-01")', 0),
        ('=DATEVALUE("1903-12-31")', "#VALUE!"),
        ('=COUNTIF(A2:A4,">=2024-01-02")', 2),
        ("=COUPNCD(DATE(2024,1,1),DATE(2030,2,1),2)", DAY + 31),
        ("=COUPPCD(DATE(2024,1,1),DATE(2030,2,1),2)", DAY - 153),
        ('=TEXT(A2,"yyyy-mm-dd dddd")', "2024-01-01 Monday"),
        ('=TEXT(60,"yyyy-mm-dd")', "1904-03-01"),
        ('=TEXT(2957004,"yyyy-mm-dd")', "#VALUE!"),
        ('=TEXT(-1.5,"yyyy-mm-dd hh:mm")', "-1904-01-02 12:00"),
        ('=TEXT(-0.25,"h:mm")', "-6:00"),
        # A section for negative numbers shows only the sign in its own text.
        ('=TEXT(-0.25,"h:mm;h:mm")', "6:00"),
        ('=TEXT(-0.25,"h:mm;[Red](h:mm)")', "(6:00)"),
        ('=TEXT(-0.25,"[>=0]0;[<0]h:mm;0")', "6:00"),
    ],
)
async def test_formulas(call: ToolCall, book: Path, formula: str, expected: Any) -> None:
    await call("write_range", **BOOK, at="E1", rows=[[formula]])
    assert (await call("read_range", **BOOK, range="E1"))["values"] == [[expected]]


async def test_the_result_stored_in_the_file(
    call: ToolCall, book: Path, request: pytest.FixtureRequest
) -> None:
    if request.config.getoption("--lazy-sheets"):
        pytest.skip("large sheets store no results")
    await call("write_range", **BOOK, at="E1", rows=[["=A2+0"]])
    assert load_workbook(book, data_only=True)["Data"]["E1"].value == DAY


@pytest.mark.parametrize(
    ("formula", "number_format", "expected"),
    [
        ("=43831", "yyyy-mm-dd", "2024-01-02"),
        ("=0", "yyyy-mm-dd", "1904-01-01"),
        ("=0.5", "yyyy-mm-dd hh:mm", "1904-01-01T12:00:00"),
        ("=0", "YYYY-MM-DD", "1904-01-01"),
        ("=0", "mmm", "1904-01-01"),
        ("=0.25", "mmm h:mm", "1904-01-01T06:00:00"),
        ("=0.25", "h:mm;[Red]yyyy-mm-dd", "06:00:00"),
        ("=0.5", "hh:mm", "12:00:00"),
        ("=0.25", "mm h:mm", "1904-01-01T06:00:00"),
        ("=0", "h:mm;h:mm;yyyy-mm-dd", "1904-01-01"),
        ("=0.25", "h mmm", "1904-01-01T06:00:00"),
        ("=0.25", "h:mm AM/PM", "06:00:00"),
        ("=0.25", "h:mm;ggge", "06:00:00"),
        ("=0", "[DBNum1][$-804]yyyy-mm-dd", "1904-01-01"),
        ("=0", "[>1]yyyy-mm-dd;[<0]hh:mm", "00:00:00"),
        ("=0.5", 'hh:mm "day"', "12:00:00"),
        ("=0.5", "[Red]mm:ss", "12:00:00"),
    ],
)
async def test_a_result_with_a_date_format_reads_as_its_date(
    call: ToolCall, book: Path, formula: str, number_format: str, expected: str
) -> None:
    workbook = load_workbook(book)
    workbook["Data"]["E1"] = formula
    workbook["Data"]["E1"].number_format = number_format
    workbook.save(book)
    assert (await call("read_range", **BOOK, range="E1"))["values"] == [[expected]]


async def test_an_array_formula_spills_the_workbooks_serial_numbers(
    call: ToolCall, book: Path
) -> None:
    await call("write_range", **BOOK, at="E1", rows=[["=A2:A4+0"]])
    values = (await call("read_range", **BOOK, range="E1:E3"))["values"]
    assert values == [[DAY], [DAY + 1], [DAY + 2]]


async def test_the_steps_of_a_formula(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="E1", rows=[["=A2+1"]])
    trace = await call("trace_formula", **BOOK, range="E1", direction="evaluate")
    assert trace["steps"][-1]["value"] == str(DAY + 1)


async def test_goal_seek_from_a_date(call: ToolCall, book: Path) -> None:
    # Of the two solutions the search finds the one near the date it starts from.
    await call("write_range", **BOOK, at="E1", rows=[[f"=(A2-{DAY - 5})*(A2-{DAY + 1470})"]])
    where = {**BOOK, "cell": "E1", "changing_cell": "A2"}
    found = await call("goal_seek", **where, target=0)
    assert found["value"] == pytest.approx(DAY - 5, abs=0.01)


async def test_pasting_values_gives_the_workbooks_serial_number(call: ToolCall, book: Path) -> None:
    await call("copy_range", **BOOK, range="A2", at="E1", paste="values")
    assert data(book)["E1"].value == DAY


async def test_date_validation(call: ToolCall, book: Path) -> None:
    rule = {"type": "date", "operator": "between", "minimum": "1904-01-01", "maximum": "2024-01-02"}
    await call("add_data_validation", **BOOK, range="E1", rule=rule)
    stored = data(book).data_validations.dataValidation[0]
    assert (stored.formula1, stored.formula2) == ("0", str(DAY + 1))


async def test_a_pivot_table_uses_the_workbooks_serial_numbers(call: ToolCall, book: Path) -> None:
    await call("create_sheet", path="t.xlsx", new_name="Pivot")
    await call(
        "create_pivot_table",
        path="t.xlsx",
        source="Data!A1:C4",
        row_fields=["Day"],
        value_fields=[{"field": name, "function": "max"} for name in ("Day", "Time")],
        sheet="Pivot",
        at="A3",
        name="Days",
    )

    def figures() -> list[list[Any]]:
        return [
            [
                to_excel(c.value, CALENDAR_MAC_1904) if c.value and c.is_date else c.value
                for c in row
            ]
            for row in data(book, "Pivot")["A5:C8"]
        ]

    first, second, third = [DAY, DAY, 0.25], [DAY + 1, DAY + 1, 0.5], [DAY + 2, DAY + 2, 0.75]
    assert figures() == [first, second, third, ["Grand Total", DAY + 2, 0.75]]

    timeline = {"level": "days", "start": "1904-01-01", "end": "2024-01-02"}
    target = {"sheet": "Pivot", "name": "Days"}
    where = {"path": "t.xlsx", "sheet": "Pivot", "target": target}
    await call("add_slicer", **where, at="F3", field="Day", timeline=timeline)
    # The second slicer makes the PivotTable again from what the file stores.
    await call("add_slicer", **where, at="F15", field="Amount", selected_items=["1", "2"])
    assert figures()[:3] == [first, second, ["Grand Total", DAY + 1, 0.5]]
    stored = sheet_pivots(load_workbook(book)["Pivot"])[0].filters[0]
    assert (stored.stringValue1, stored.stringValue2) == ("0", str(DAY + 1))


async def test_a_pivot_table_of_times_counts_them_from_1904(call: ToolCall, book: Path) -> None:
    """Excel does not open a file with a time of 1899 in the cache of a 1904 workbook."""
    await call("create_sheet", path="t.xlsx", new_name="Pivot")
    await call(
        "create_pivot_table",
        path="t.xlsx",
        source="Data!A1:C4",
        row_fields=["Time"],
        value_fields=[{"field": "Amount"}],
        field_settings=[{"field": "Time", "show_items": ["06:00:00", "18:00:00"]}],
        sheet="Pivot",
        at="A3",
    )
    shown = data(book, "Pivot")
    assert [shown[f"A{row}"].value for row in (4, 5)] == [dt.time(6), dt.time(18)]
    cache = sheet_pivots(shown)[0].cache.cacheFields[2].sharedItems
    assert cache.minDate == dt.datetime(1904, 1, 1, 6)
    assert next(item.v for item in cache._fields) == dt.datetime(1904, 1, 1, 6)


@pytest.mark.parametrize(
    ("epoch", "serial", "day"),
    [
        (CALENDAR_MAC_1904, "0", dt.date(1904, 1, 1)),
        (WINDOWS_EPOCH, "59", dt.date(1900, 2, 28)),
        (WINDOWS_EPOCH, "61", dt.date(1900, 3, 1)),
    ],
)
def test_the_stored_day_of_a_timeline(epoch: dt.datetime, serial: str, day: dt.date) -> None:
    from excel_mcp.operations.pivot_rebuild import _date  # pyright: ignore[reportPrivateUsage]

    assert _date(serial, epoch) == day


@pytest.mark.parametrize("stored", [False, True], ids=["not_stored", "stored"])
async def test_export_csv_formatted_uses_the_1904_date_system(
    call: ToolCall, files: Path, stored: bool
) -> None:
    workbook = Workbook()
    workbook.epoch = CALENDAR_MAC_1904
    sheet = workbook.worksheets[0]
    sheet.title = "M1904"
    rows: list[tuple[float, str, str, str]] = [
        (0, "yyyy-mm-dd", "1904-01-01", "1904-01-01"),
        (0.5, "yyyy-mm-dd hh:mm", "1904-01-01 12:00", "1904-01-01 12:00"),
        (-0.5, "[h]:mm", "-12:00", "'-12:00"),
        (-0.25, "h:mm", "-6:00", "'-6:00"),
        (-1.5, "yyyy-mm-dd hh:mm", "-1904-01-02 12:00", "'-1904-01-02 12:00"),
        (60, "yyyy-mm-dd", "1904-03-01", "1904-03-01"),
        (-1, "yyyy-mm-dd;0.00", "1.00", "1.00"),
        (-0.5, "h:mm;h:mm", "12:00", "12:00"),
        (-0.5, "h:mm;[Red]-h:mm", "-12:00", "'-12:00"),
        (-0.5, "[h]:mm;[Red]([h]:mm)", "(12:00)", "(12:00)"),
    ]
    for row_index, (serial, fmt, _, _) in enumerate(rows, start=1):
        sheet.cell(row_index, 1, serial).number_format = fmt
        sheet.cell(row_index, 2, f"={serial}").number_format = fmt
    workbook.save(files / "m1904.xlsx")
    if stored:
        await call("write_range", path="m1904.xlsx", sheet="M1904", at="D1", rows=[["note"]])

    await call(
        "export_csv",
        path="m1904.xlsx",
        sheet="M1904",
        range=f"A1:B{len(rows)}",
        csv_path="raw.csv",
        formatted=True,
        escape_formulas=False,
    )
    raw_lines = (files / "raw.csv").read_bytes().decode("utf-8").split("\r\n")[:-1]
    assert raw_lines == [f"{raw},{raw}" for _, _, raw, _ in rows]

    await call(
        "export_csv",
        path="m1904.xlsx",
        sheet="M1904",
        range=f"A1:B{len(rows)}",
        csv_path="escaped.csv",
        formatted=True,
        escape_formulas=True,
    )
    escaped_lines = (files / "escaped.csv").read_bytes().decode("utf-8").split("\r\n")[:-1]
    assert escaped_lines == [f"{escaped},{escaped}" for _, _, _, escaped in rows]
