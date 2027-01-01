import datetime as dt
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from openpyxl.worksheet.formula import ArrayFormula

from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations.columns import find_column
from excel_mcp.refs import CellRange
from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio


def column(path: Path, sheet: str, letter: str, last: int) -> list[object]:
    worksheet = load_workbook(path)[sheet]
    return [worksheet[f"{letter}{row}"].value for row in range(1, last + 1)]


@pytest.fixture
def mixed(files: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet.append(["Name", "Score", "Double"])
    rows = [("pear", 5), ("Apple", None), ("banana", 2), (True, 9), ("apple", 5), (3, 1), (None, 7)]
    for index, (name, score) in enumerate(rows, start=2):
        sheet.append([name, score, f"=B{index}*2"])
    sheet["A3"].font = Font(bold=True)
    sheet["A3"].comment = Comment("first apple", "me")
    path = files / "mixed.xlsx"
    workbook.save(path)
    return path


async def test_sort_orders_like_excel(call: ToolCall, mixed: Path) -> None:
    await call(
        "sort_range",
        path="mixed.xlsx",
        sheet="Data",
        range="A1:C8",
        sort_by=[{"column": "Name"}],
    )
    # Numbers, text (ignoring case, stable among equals), booleans, then blanks last.
    assert column(mixed, "Data", "A", 8) == [
        "Name",
        3,
        "Apple",
        "apple",
        "banana",
        "pear",
        True,
        None,
    ]


async def test_sort_descending_keeps_blanks_last_and_rows_together(
    call: ToolCall, mixed: Path
) -> None:
    await call(
        "sort_range",
        path="mixed.xlsx",
        sheet="Data",
        range="A1:C8",
        sort_by=[{"column": "B", "order": "descending"}, {"column": "Name"}],
    )
    sheet = load_workbook(mixed)["Data"]
    assert [sheet[f"B{row}"].value for row in range(2, 9)] == [9, 7, 5, 5, 2, 1, None]
    assert [sheet[f"A{row}"].value for row in (4, 5)] == ["apple", "pear"]
    assert sheet["A8"].value == "Apple"


async def test_sort_moves_formulas_styles_and_notes_with_their_row(
    call: ToolCall, mixed: Path
) -> None:
    await call(
        "sort_range", path="mixed.xlsx", sheet="Data", range="A1:C8", sort_by=[{"column": "Score"}]
    )
    sheet = load_workbook(mixed)["Data"]
    assert [sheet[f"C{row}"].value for row in range(2, 5)] == ["=B2*2", "=B3*2", "=B4*2"]
    assert sheet["B2"].value == 1
    # "Apple" (blank score) is last, and its bold font and note went with it.
    assert sheet["A8"].value == "Apple" and sheet["A8"].font.bold
    assert sheet["A8"].comment is not None and sheet["A8"].comment.text == "first apple"
    assert sheet["A3"].comment is None


async def test_sort_without_header_row(call: ToolCall, mixed: Path) -> None:
    await call(
        "sort_range",
        path="mixed.xlsx",
        sheet="Data",
        range="B1:B8",
        sort_by=[{"column": "B"}],
        has_header=False,
    )
    assert column(mixed, "Data", "B", 8) == [1, 2, 5, 5, 7, 9, "Score", None]


@pytest.fixture
def sales(files: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    rows = [("West", 500), ("East", 300), ("West", 100), ("East", 400), ("West", 200)]
    sheet.append(["Region", "Amount", "Double"])
    for index, (region, amount) in enumerate(rows, start=2):
        sheet.append([region, amount, f"=B{index}*2"])
    path = files / "sales.xlsx"
    workbook.save(path)
    return path


@pytest.mark.parametrize("table", [False, True], ids=["sheet-filter", "table-filter"])
async def test_sort_leaves_filtered_out_rows_in_place(
    call: ToolCall, sales: Path, table: bool
) -> None:
    if table:
        await call("set_table", path="sales.xlsx", sheet="Data", range="A1:C6", name="Sales")
    west = [{"column": "Region", "type": "values", "values": ["West"]}]
    await call(
        "set_sheet_layout",
        path="sales.xlsx",
        sheet="Data",
        layout={"auto_filter": {"range": "Sales" if table else "A1:C6", "filters": west}},
    )
    result = await call(
        "sort_range",
        path="sales.xlsx",
        sheet="Data",
        range="A1:C6",
        sort_by=[{"column": "Amount"}],
    )
    assert column(sales, "Data", "A", 6) == ["Region", "West", "East", "West", "East", "West"]
    assert column(sales, "Data", "B", 6) == ["Amount", 100, 300, 200, 400, 500]
    assert column(sales, "Data", "C", 6)[1:] == [f"=B{row}*2" for row in range(2, 7)]
    dimensions = load_workbook(sales)["Data"].row_dimensions
    assert [row for row in range(1, 7) if dimensions[row].hidden] == [3, 5]
    assert result["note"] == "Hidden rows left in place: 2."


async def test_sort_needs_two_visible_rows(
    call: ToolCall, call_error: ToolCall, sales: Path
) -> None:
    await call(
        "set_sheet_layout",
        path="sales.xlsx",
        sheet="Data",
        layout={"rows": [{"span": "3:6", "action": "hide"}]},
    )
    message = await call_error(
        "sort_range",
        path="sales.xlsx",
        sheet="Data",
        range="A1:C6",
        sort_by=[{"column": "Amount"}],
    )
    assert "fewer than two visible rows" in message
    assert column(sales, "Data", "B", 6) == ["Amount", 500, 300, 100, 400, 200]


async def test_sort_rejects_hidden_groups_and_arrays(call_error: ToolCall, sales: Path) -> None:
    async def rejected() -> str:
        before = sales.read_bytes()
        message = await call_error(
            "sort_range",
            path="sales.xlsx",
            sheet="Data",
            range="A1:C6",
            sort_by=[{"column": "Amount"}],
        )
        assert sales.read_bytes() == before
        return message

    workbook = load_workbook(sales)
    sheet = workbook["Data"]
    sheet.row_dimensions.group(2, 3, hidden=True)
    workbook.save(sales)
    assert "outline group" in await rejected()

    sheet.row_dimensions[2].outlineLevel = sheet.row_dimensions[3].outlineLevel = 0
    sheet["C3"] = ArrayFormula("C3:C4", "=B3:B4*2")
    workbook.save(sales)
    assert "C3 holds an array" in await rejected()


async def test_sort_rejects_bad_requests(call_error: ToolCall, mixed: Path) -> None:
    message = await call_error(
        "sort_range", path="mixed.xlsx", sheet="Data", range="A1:C8", sort_by=[{"column": "Nope"}]
    )
    assert "Name" in message and "column letter" in message
    message = await call_error(
        "sort_range", path="mixed.xlsx", sheet="Data", range="A1:C8", sort_by=[{"column": "C"}]
    )
    assert "C2 is a formula" in message
    message = await call_error(
        "sort_range", path="mixed.xlsx", sheet="Data", range="A1:C1", sort_by=[{"column": "A"}]
    )
    assert "fewer than two rows" in message
    workbook = load_workbook(mixed)
    workbook["Data"].merge_cells("A9:B9")
    workbook.save(mixed)
    message = await call_error(
        "sort_range", path="mixed.xlsx", sheet="Data", range="A1:C9", sort_by=[{"column": "A"}]
    )
    assert "merged" in message


async def test_sort_refuses_paths_outside_the_sandbox(call_error: ToolCall) -> None:
    message = await call_error(
        "sort_range", path="../x.xlsx", sheet="Data", range="A1:B3", sort_by=[{"column": "A"}]
    )
    assert "outside" in message or "not allowed" in message


async def test_defined_names_roundtrip(call: ToolCall, sample: Path) -> None:
    await call("set_defined_name", path="sales.xlsx", name="Units", refers_to="=Data!$C$2:$C$5")
    await call("set_defined_name", path="sales.xlsx", name="Tax", refers_to="0.075")
    await call("set_defined_name", path="sales.xlsx", name="Tax", refers_to="0.1", sheet="Report")
    result = await call("set_defined_name", path="sales.xlsx", name="Tax", refers_to="0.2")
    assert result == {"name": "Tax", "note": "Replaced the earlier definition."}
    names = (await call("describe_workbook", path="sales.xlsx"))["defined_names"]
    assert names == [
        {"name": "Tax", "refers_to": "0.2"},
        {"name": "Units", "refers_to": "Data!$C$2:$C$5"},
        {"name": "Tax", "refers_to": "0.1", "sheet": "Report"},
    ]
    await call("delete_defined_name", path="sales.xlsx", name="Tax", sheet="Report")
    await call("delete_defined_name", path="sales.xlsx", name="Tax")
    workbook = load_workbook(sample)
    assert list(workbook.defined_names) == ["Units"]
    assert not workbook["Report"].defined_names


async def test_defined_names_are_not_case_sensitive(call: ToolCall, sample: Path) -> None:
    await call("set_defined_name", path="sales.xlsx", name="TaxRate", refers_to="0.075")
    result = await call("set_defined_name", path="sales.xlsx", name="TAXRATE", refers_to="0.1")
    assert result == {"name": "TAXRATE", "note": "Replaced the earlier definition."}
    names = (await call("describe_workbook", path="sales.xlsx"))["defined_names"]
    assert names == [{"name": "TAXRATE", "refers_to": "0.1"}]
    await call("delete_defined_name", path="sales.xlsx", name="taxrate")
    assert list(load_workbook(sample).defined_names) == []


@pytest.mark.parametrize(
    ("name", "refers_to", "expected"),
    [
        ("A1", "Data!A1", "Invalid name"),
        ("my name", "Data!A1", "Invalid name"),
        ("ok", 'WEBSERVICE("http://x")', "WEBSERVICE"),
        ("ok", "[1]Sheet1!A1", "other workbooks"),
        ("ok", "Missing!A1", "not a sheet"),
        ("ok", 'WEBSERVICE("A1")', "WEBSERVICE"),
        ("ok", " ", "empty"),
    ],
)
async def test_defined_name_rejects_unsafe_input(
    call_error: ToolCall, sample: Path, name: str, refers_to: str, expected: str
) -> None:
    before = sample.read_bytes()
    message = await call_error(
        "set_defined_name", path="sales.xlsx", name=name, refers_to=refers_to
    )
    assert expected in message
    assert sample.read_bytes() == before


async def test_delete_unknown_name_is_an_error(call_error: ToolCall, sample: Path) -> None:
    message = await call_error("delete_defined_name", path="sales.xlsx", name="Nope")
    assert "No name 'Nope'" in message


async def test_notes_roundtrip(call: ToolCall, sample: Path) -> None:
    await call(
        "set_note", path="sales.xlsx", sheet="Data", cell="C2", text="Check this", author="Ann"
    )
    await call("set_note", path="sales.xlsx", sheet="Data", cell="C2", text="Checked")
    await call("set_note", path="sales.xlsx", sheet="Data", cell="A1", text="Header")
    details = await call("describe_sheet", path="sales.xlsx", sheet="Data")
    assert details["notes"] == [
        {"cell": "A1", "text": "Header", "author": "Claude"},
        {"cell": "C2", "text": "Checked", "author": "Claude"},
    ]
    saved = load_workbook(sample)["Data"]
    assert saved["C2"].comment is not None and saved["C2"].comment.text == "Checked"
    await call("delete_note", path="sales.xlsx", sheet="Data", cell="C2")
    details = await call("describe_sheet", path="sales.xlsx", sheet="Data")
    assert [note["cell"] for note in details["notes"]] == ["A1"]


async def test_note_errors(call_error: ToolCall, sample: Path) -> None:
    assert "has no note" in await call_error(
        "delete_note", path="sales.xlsx", sheet="Data", cell="B2"
    )
    assert "Sheet 'X' not found" in await call_error(
        "set_note", path="sales.xlsx", sheet="X", cell="B2", text="hi"
    )
    assert "empty" in await call_error(
        "set_note", path="sales.xlsx", sheet="Data", cell="B2", text="  "
    )


async def test_text_order_matches_excel(call: ToolCall, files: Path) -> None:
    words = [
        "x-y",
        "Zz",
        "éclair",
        "xy",
        "eclair",
        "ECLAIR",
        "x y",
        "coop",
        "#z",
        "co-op",
        "zz",
        "1a",
    ]
    workbook = Workbook()
    workbook.worksheets[0].title = "Data"
    for word in words:
        workbook.worksheets[0].append([word])
    workbook.save(files / "words.xlsx")
    await call(
        "sort_range",
        path="words.xlsx",
        sheet="Data",
        range="A1:A12",
        sort_by=[{"column": "A"}],
        has_header=False,
    )
    # The order Excel's own Range.Sort gives: case and hyphens ignored first, then accents.
    assert column(files / "words.xlsx", "Data", "A", 12) == [
        "#z",
        "1a",
        "coop",
        "co-op",
        "eclair",
        "ECLAIR",
        "éclair",
        "x y",
        "xy",
        "x-y",
        "Zz",
        "zz",
    ]


def test_find_column_blank_header_is_not_named_none() -> None:
    # A blank header cell must not match the column name "None" (the text of
    # Python's None): sorting/filtering by "None" would silently pick the
    # blank-headed column instead of reporting an unknown column.
    sheet = Workbook().worksheets[0]
    sheet.append(["Name", None, "City"])
    area = CellRange(1, 1, 5, 3)
    with pytest.raises(InvalidArgumentError, match="is not in"):
        find_column(sheet, area, "None", has_header=True)
    # A header that really reads "None" still matches, blank neighbours aside.
    sheet["A1"] = "None"
    assert find_column(sheet, area, "none", has_header=True) == 1
    # Column letters are read with the same trimming as header names.
    assert find_column(sheet, area, " B ", has_header=True) == 2


@pytest.mark.parametrize("key", ["año", "年纪"])
@pytest.mark.parametrize("has_header", [True, False])
def test_find_column_unknown_non_ascii_name_is_refused(key: str, has_header: bool) -> None:
    sheet = Workbook().active
    assert sheet is not None
    sheet.append(["姓名", "年龄"])
    area = CellRange(1, 1, 2, 2)
    with pytest.raises(InvalidArgumentError, match="is not in A1:B2"):
        find_column(sheet, area, key, has_header)


@pytest.fixture
def dates_1904(files: Path) -> Path:
    """43831 is 2 January 2024 in the 1904 date system."""
    workbook = Workbook()
    workbook.epoch = CALENDAR_MAC_1904
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    for value in ("Key", 43831, dt.datetime(2024, 1, 1), dt.datetime(2024, 1, 2)):
        sheet.append([value])
    path = files / "dates.xlsx"
    workbook.save(path)
    return path


async def test_sort_uses_the_workbooks_date_system(call: ToolCall, dates_1904: Path) -> None:
    where = {"path": "dates.xlsx", "sheet": "Data", "range": "A1:A4"}
    await call("sort_range", **where, sort_by=[{"column": "Key"}])
    first, second = dt.datetime(2024, 1, 1), dt.datetime(2024, 1, 2)
    assert column(dates_1904, "Data", "A", 4) == ["Key", first, 43831, second]


@pytest.mark.parametrize(
    ("formula", "down", "up"),
    [
        ("=Data!A5+A5", "=Data!A5+A7", "=Data!A5+A3"),
        ("=SUM(Data!A5:Data!B5)", "=SUM(Data!A5:Data!B5)", "=SUM(Data!A5:Data!B5)"),
        ("=SUM(A5:Data!B5)", "=SUM(A7:Data!B5)", "=SUM(A3:Data!B5)"),
        ("=SUM(Other!5:5)", "=SUM(Other!5:5)", "=SUM(Other!5:5)"),
        ("=A2", "=A4", "=#REF!"),
        ("=SUM(1048575:1048575)", "=SUM(#REF!)", "=SUM(1048573:1048573)"),
    ],
)
async def test_sorted_formulas_are_what_excel_makes_them(
    call: ToolCall, files: Path, formula: str, down: str, up: str
) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    workbook.create_sheet("Other")
    for row, number in zip(range(3, 8), (5, 4, 3, 2, 1), strict=True):
        sheet[f"A{row}"] = number
    sheet["D5"] = formula
    workbook.save(files / "sort.xlsx")
    sort = {"path": "sort.xlsx", "sheet": "Data", "has_header": False}
    await call("sort_range", **sort, range="A5:D7", sort_by=[{"column": "A"}])
    assert load_workbook(files / "sort.xlsx")["Data"]["D7"].value == down
    workbook.save(files / "sort.xlsx")
    await call("sort_range", **sort, range="A3:D5", sort_by=[{"column": "A"}])
    assert load_workbook(files / "sort.xlsx")["Data"]["D3"].value == up
