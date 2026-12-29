"""Table columns follow their header cells, whichever tool changes them, as in Excel.

The expected names are what Excel makes of the same edits."""

import re
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table

from excel_mcp.config import Limits
from excel_mcp.errors import LimitExceededError
from excel_mcp.lazy_workbook import LazyCells
from excel_mcp.paths import PathPolicy
from excel_mcp.workspace import Workspace
from tests.conftest import ToolCall, lazily

pytestmark = pytest.mark.anyio


async def _table(call: ToolCall, files: Path, headers: list[object] | None = None) -> Path:
    path = files / "table.xlsx"
    rows = [headers or ["Price", "Qty"], [10, 2], [20, 3]]
    await call("create_workbook", path=str(path), sheets=["S", "Other"])
    await call("write_range", path=str(path), sheet="S", at="A1", rows=rows)
    await call("set_table", path=str(path), sheet="S", range="A1:B3", name="Sales")
    return path


def _workspace(files: Path, limits: Limits) -> Workspace:
    return Workspace(PathPolicy([files]), limits, allow_macro_workbooks=False)


def _columns(path: Path) -> list[str]:
    return [column.name for column in load_workbook(path)["S"].tables["Sales"].tableColumns]


async def test_replacing_in_a_header_renames_the_column_and_its_references(
    call: ToolCall, files: Path
) -> None:
    path = await _table(call, files)
    formulas = [["=SUM(Sales[Price])", "=SUM(Sales[[Price]:[Qty]])", '="Sales[Price]"']]
    await call("write_range", path=str(path), sheet="Other", at="A1", rows=formulas)
    await call("replace_cells", path=str(path), query="Price", replacement="Cost", sheet="S")
    assert _columns(path) == ["Cost", "Qty"]
    other = load_workbook(path)["Other"]
    assert [other.cell(1, column).value for column in (1, 2, 3)] == [
        "=SUM(Sales[Cost])",
        "=SUM(Sales[[Cost]:[Qty]])",
        '="Sales[Price]"',
    ]
    read = await call("read_range", path=str(path), sheet="Other", range="A1:B1")
    assert read["values"] == [[30, 35]]


@pytest.mark.parametrize(
    ("headers", "columns"),
    [
        (["Cost"], ["Cost", "Qty"]),
        (["price"], ["price", "Qty"]),
        ([5], ["5", "Qty"]),
        ([1.5], ["1.5", "Qty"]),
        ([True], ["TRUE", "Qty"]),
        (["Qty"], ["Qty", "Qty2"]),
        (["Same", "same"], ["Same", "same2"]),
        (["Qty", "Price"], ["Qty", "Price"]),
        ([None, None], ["Column1", "Column2"]),
    ],
)
async def test_a_written_header_names_its_column(
    call: ToolCall, files: Path, headers: list[object], columns: list[str]
) -> None:
    path = await _table(call, files)
    if headers == [None, None]:
        await call("clear_range", path=str(path), sheet="S", range="A1:B1")
    else:
        await call("write_range", path=str(path), sheet="S", at="A1", rows=[headers])
    assert _columns(path) == columns
    sheet = load_workbook(path)["S"]
    assert [sheet["A1"].value, sheet["B1"].value] == columns


async def test_a_header_with_outer_spaces_keeps_its_brackets(call: ToolCall, files: Path) -> None:
    path = await _table(call, files)
    await call("write_range", path=str(path), sheet="S", at="D1", rows=[["=SUM(Sales[Price])"]])
    await call("write_range", path=str(path), sheet="S", at="A1", rows=[[" Unit "]])
    assert load_workbook(path)["S"]["D1"].value == "=SUM(Sales[[ Unit ]])"


async def test_swapped_headers_swap_their_references(call: ToolCall, files: Path) -> None:
    path = await _table(call, files)
    await call("write_range", path=str(path), sheet="S", at="D1", rows=[["=SUM(Sales[Price])/1"]])
    await call("write_range", path=str(path), sheet="S", at="A1", rows=[["Qty", "Price"]])
    assert load_workbook(path)["S"]["D1"].value == "=SUM(Sales[Qty])/1"


async def test_calculated_columns_rules_and_names_follow_a_renamed_column(
    call: ToolCall, files: Path
) -> None:
    path = await _table(call, files)
    await call("write_range", path=str(path), sheet="S", at="C1", rows=[["Total"]])
    await call(
        "set_table",
        path=str(path),
        sheet="S",
        name="Sales",
        range="A1:C3",
        options={"columns": [{"name": "Total", "formula": "=[@Price]*[@Qty]"}]},
    )
    await call("set_defined_name", path=str(path), name="prices", refers_to="=Sales[Price]")
    await call("write_range", path=str(path), sheet="S", at="A1", rows=[["Unit [net]"]])
    workbook = load_workbook(path)
    stored = "Sales[[#This Row],[Unit '[net']]]*Sales[[#This Row],[Qty]]"
    assert workbook["S"]["C2"].value == f"={stored}"
    column = workbook["S"].tables["Sales"].tableColumns[2]
    assert column.calculatedColumnFormula.attr_text == stored
    assert workbook.defined_names["prices"].attr_text == "Sales[Unit '[net']]"


async def test_a_slicer_follows_the_renamed_column(call: ToolCall, files: Path) -> None:
    path = await _table(call, files)
    target = {"sheet": "S", "name": "Sales"}
    await call("add_slicer", path=str(path), sheet="S", target=target, field="Qty", at="E2")
    await call("write_range", path=str(path), sheet="S", at="B1", rows=[["R&D count"]])
    with zipfile.ZipFile(path) as package:
        part = next(name for name in package.namelist() if "slicerCache" in name)
        assert re.findall(rb'sourceName="([^"]*)"', package.read(part)) == [b"R&amp;D count"]


async def test_a_line_break_in_a_header_is_stored_as_excel_stores_it(
    call: ToolCall, files: Path
) -> None:
    path = await _table(call, files)
    await call("write_range", path=str(path), sheet="S", at="D1", rows=[["=SUM(Sales[Price])"]])
    await call("write_range", path=str(path), sheet="S", at="A1", rows=[["Unit\nprice"]])
    assert _columns(path) == ["Unit\nprice", "Qty"]
    assert load_workbook(path)["S"]["D1"].value == "=SUM(Sales[Unit\nprice])"
    with zipfile.ZipFile(path) as package:
        assert b'name="Unit_x000a_price"' in package.read("xl/tables/table1.xml")


@pytest.mark.parametrize(
    ("value", "message"), [("=1+1", "no formula"), ("x" * 256, "at most 255 characters")]
)
async def test_a_header_no_column_can_have_is_refused(
    call: ToolCall, call_error: ToolCall, files: Path, value: str, message: str
) -> None:
    path = await _table(call, files)
    before = path.read_bytes()
    assert message in await call_error(
        "write_range", path=str(path), sheet="S", at="A1", rows=[[value]]
    )
    assert path.read_bytes() == before


async def test_many_equal_headers_are_numbered_in_time(call: ToolCall, files: Path) -> None:
    path = files / "wide.xlsx"
    names = [f"c{number}" for number in range(4000)]
    await call("create_workbook", path=str(path), sheets=["S"])
    await call("write_range", path=str(path), sheet="S", at="A1", rows=[names, [1] * 4000])
    await call("set_table", path=str(path), sheet="S", range="A1:EWV2", name="Sales")
    await call("write_range", path=str(path), sheet="S", at="A1", rows=[["x"] * 4000])
    assert _columns(path)[-1] == "x4000"


async def _formula_after(
    call: ToolCall, path: Path, formula: str, header: str, at: str = "A1"
) -> object:
    """What a formula on another sheet is after a header of the table was written."""
    await call("write_range", path=str(path), sheet="Other", at="A1", rows=[[formula]])
    await call("write_range", path=str(path), sheet="S", at=at, rows=[[header]])
    return load_workbook(path)["Other"]["A1"].value


@pytest.mark.parametrize(
    ("formula", "expected", "result"),
    [
        ("=SUM(Sales[@Price])", "=SUM(Sales['@Price])", 5),
        ("=SUM(Sales['@Price])", "=SUM(Sales['@Price])", 5),
        ("=SUM(Sales[Price])", "=SUM(Sales[Cost])", 30),
        ("=SUM(Sales[[Price]:['@Price]])", "=SUM(Sales[[Cost]:['@Price]])", 35),
    ],
)
async def test_a_column_that_starts_with_an_at_sign_is_not_taken_for_this_row(
    call: ToolCall, files: Path, formula: str, expected: str, result: int
) -> None:
    path = await _table(call, files, ["Price", "@Price"])
    assert await _formula_after(call, path, formula, "Cost") == expected
    read = await call("read_range", path=str(path), sheet="Other", range="A1")
    assert read["values"] == [[result]]


async def test_a_column_named_only_at_survives_an_unrelated_edit(
    call: ToolCall, files: Path
) -> None:
    path = await _table(call, files, ["Price", "@"])
    workbook = load_workbook(path)
    workbook["S"]["D1"] = "=SUM(Sales[@])"  # Excel stores the literal column name this way.
    workbook.save(path)
    workbook.close()
    await call("write_range", path=str(path), sheet="S", at="E5", rows=[[5]])
    read = await call("read_range", path=str(path), sheet="S", range="D1")
    assert read["values"] == [[5]]
    await call("write_range", path=str(path), sheet="S", at="B1", rows=[["Qty"]])
    assert load_workbook(path)["S"]["D1"].value == "=SUM(Sales[Qty])"


async def test_expanding_this_row_cannot_truncate_a_formula(
    call_error: ToolCall, files: Path
) -> None:
    path = files / "long.xlsx"
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.append(["Price", "Qty"])
    sheet.append([1, 2])
    sheet.add_table(Table(displayName="T" * 200, ref="A1:B2"))
    workbook.save(path)
    workbook.close()
    before = path.read_bytes()
    formula = "=SUM(" + ",".join(["[@Price]"] * 200) + ")"
    message = await call_error(
        "write_range", path=str(path), sheet="Sheet", at="B2", rows=[[formula]]
    )
    assert "8,192" in message
    assert path.read_bytes() == before


async def test_columns_with_an_unmatched_bracket_are_renamed_and_calculated(
    call: ToolCall, files: Path
) -> None:
    path = await _table(call, files, ["x[", "Qty"])
    formula = "=SUM(Sales[x'[],Sales[Qty])"
    await call("write_range", path=str(path), sheet="Other", at="A1", rows=[[formula]])
    for at, header, expected in (
        ("B1", "Count", "=SUM(Sales[x'[],Sales[Count])"),
        ("A1", "y]", "=SUM(Sales[y']],Sales[Count])"),
        ("A1", "[", "=SUM(Sales['[],Sales[Count])"),
    ):
        await call("write_range", path=str(path), sheet="S", at=at, rows=[[header]])
        assert load_workbook(path)["Other"]["A1"].value == expected
    read = await call("read_range", path=str(path), sheet="Other", range="A1")
    assert read["values"] == [[35]]
    await call("copy_range", path=str(path), sheet="Other", range="A1", at="C5")
    assert load_workbook(path)["Other"]["C5"].value == expected


async def test_a_rename_that_makes_a_formula_too_long_is_refused(
    call: ToolCall, call_error: ToolCall, files: Path
) -> None:
    path = await _table(call, files)
    formula = "=" + "+".join(["SUM(Sales[Price])"] * 400)
    await call("write_range", path=str(path), sheet="Other", at="A1", rows=[[formula]])
    before = path.read_bytes()
    message = await call_error(
        "write_range", path=str(path), sheet="S", at="A1", rows=[["p" * 200]]
    )
    assert "longer than 8,192 characters" in message
    assert path.read_bytes() == before


async def test_a_numbered_header_stays_within_the_longest_header(
    call: ToolCall, files: Path
) -> None:
    path = await _table(call, files)
    await call("write_range", path=str(path), sheet="S", at="A1", rows=[["x" * 255] * 2])
    assert _columns(path) == ["x" * 255, "x" * 254 + "2"]


@pytest.mark.parametrize(
    ("formula", "stored"),
    [
        ("=[@Price]*2", "=Sales[[#This Row],[Price]]*2"),
        ("=Sales[@Price]*2", "=Sales[[#This Row],[Price]]*2"),
        ("=SUM([@[Price]:[Qty]])", "=SUM(Sales[[#This Row],[Price]:[Qty]])"),
        ('="[@Price]"', '="[@Price]"'),
    ],
)
async def test_a_reference_to_this_row_is_stored_as_excel_stores_it(
    call: ToolCall, files: Path, formula: str, stored: str
) -> None:
    path = await _table(call, files)
    await call("write_range", path=str(path), sheet="S", at="B2", rows=[[formula]])
    assert load_workbook(path)["S"]["B2"].value == stored


async def test_an_edit_does_not_read_the_header_rows_it_leaves_alone(
    files: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    path = files / "tables.xlsx"
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    for row in range(1, 41):
        sheet.append([f"Head {row}" if row % 8 == 1 else row])
    for number, row in enumerate(range(1, 41, 8)):
        sheet.add_table(Table(displayName=f"T_{number}", ref=f"A{row}:A{row + 5}"))
    workbook.save(path)
    with lazily(monkeypatch), _workspace(files, Limits()).edit(str(path)) as opened:
        cells = opened.worksheets[0]._cells
        opened.worksheets[0]["C40"] = 1
    assert isinstance(cells, LazyCells)
    assert not cells.is_loaded(1)


async def test_a_rename_that_makes_the_file_too_large_to_open_is_refused(
    files: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    path = files / "large.xlsx"
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.append(["a"])
    for _ in range(300):
        sheet.append([1, None, "=SUM(Sales[a])"])
    sheet.add_table(Table(displayName="Sales", ref="A1:A301"))
    workbook.save(path)
    before = path.read_bytes()
    limits = Limits(max_file_bytes=70_000, max_unpack_factor=1)
    with (
        lazily(monkeypatch),
        pytest.raises(LimitExceededError, match="expands to more than 70,000 bytes"),
        _workspace(files, limits).edit(str(path)) as opened,
    ):
        opened.worksheets[0]["A1"] = "b" * 255
    assert path.read_bytes() == before
