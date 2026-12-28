"""Table columns follow their header cells, whichever tool changes them, as in Excel.

The expected names are what Excel makes of the same edits."""

import re
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio


async def _table(call: ToolCall, files: Path, headers: list[object] | None = None) -> Path:
    path = files / "table.xlsx"
    rows = [headers or ["Price", "Qty"], [10, 2], [20, 3]]
    await call("create_workbook", path=str(path), sheets=["S", "Other"])
    await call("write_range", path=str(path), sheet="S", at="A1", rows=rows)
    await call("set_table", path=str(path), sheet="S", range="A1:B3", name="Sales")
    return path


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
