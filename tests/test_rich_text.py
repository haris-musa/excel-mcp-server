"""An edit keeps the formatting of individual runs of text in a cell (#359)."""

from contextlib import closing
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Color

from excel_mcp import lazy_edit
from excel_mcp.config import Limits
from tests.conftest import ToolCall
from tests.package_support import FIXTURES, read_parts
from tests.test_text_limits import refused

pytestmark = pytest.mark.anyio


@pytest.fixture(params=[False, True], ids=["whole", "lazy"])
def lazy(request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch) -> bool:
    monkeypatch.setattr(lazy_edit, "LAZY_SHEET_BYTES", 0 if request.param else 1 << 30)
    return request.param


async def test_write_keeps_inline_runs_in_the_same_row_and_on_other_sheets(
    files: Path, call: ToolCall, lazy: bool
) -> None:
    path = files / "book.xlsx"
    bold = CellRichText(TextBlock(InlineFont(b=True), "Bold"), " normal")
    red = CellRichText("Some ", TextBlock(InlineFont(color=Color(rgb="FFFF0000")), "red"))
    with closing(Workbook()) as book:
        book.worksheets[0]["A1"] = bold
        book.worksheets[0]["C1"] = "=LEN(A1)"
        book.create_sheet("Other")["D5"] = red
        book.save(path)

    await call("write_range", path=path.name, sheet="Sheet", at="B1", rows=[[42]])
    data = await call("read_range", path=path.name, sheet="Sheet", range="A1:C1")
    assert data["values"] == [["Bold normal", 42, 11]]
    with closing(load_workbook(path, rich_text=True, data_only=True)) as saved:
        assert saved["Sheet"]["A1"].value == bold
        assert saved["Other"]["D5"].value == red
        if not lazy:  # Only fully loaded workbooks store calculated results.
            assert saved["Sheet"]["C1"].value == 11


async def test_edit_keeps_runs_from_the_shared_string_table(
    files: Path, call: ToolCall, lazy: bool
) -> None:
    path = files / "book.xlsx"
    parts = read_parts(FIXTURES / "excel_slicers.xlsx")
    parts["xl/sharedStrings.xml"] = parts["xl/sharedStrings.xml"].replace(
        b"<t>East</t>", b"<r><rPr><b/></rPr><t>E</t></r><r><t>ast</t></r>"
    )
    with ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    await call("replace_cells", path=path.name, query="Stout", replacement="Porter")
    data = await call("read_range", path=path.name, sheet="Data", range="A2:B2")
    assert data["values"] == [["East", "Porter"]]
    with closing(load_workbook(path, rich_text=True)) as saved:
        assert saved["Data"]["A2"].value == CellRichText(TextBlock(InlineFont(b=True), "E"), "ast")


async def test_sort_and_remove_duplicates_compare_text_but_move_the_runs(
    files: Path, call: ToolCall, lazy: bool
) -> None:
    path = files / "book.xlsx"
    bold = CellRichText(TextBlock(InlineFont(b=True), "B"), "eta")
    italic = CellRichText("Al", TextBlock(InlineFont(i=True), "pha"))
    with closing(Workbook()) as book:
        for value in ("Name", bold, italic, "beta"):
            book.worksheets[0].append([value])
        book.save(path)

    area = {"path": path.name, "sheet": "Sheet", "range": "A1:A4"}
    await call("transform_range", **area, transform={"operation": "remove_duplicates"})
    await call("sort_range", **area, sort_by=[{"column": "Name"}])
    data = await call("read_range", **area)
    assert data["values"] == [["Name"], ["Alpha"], ["Beta"]]
    with closing(load_workbook(path, rich_text=True)) as saved:
        assert saved["Sheet"]["A2"].value == italic
        assert saved["Sheet"]["A3"].value == bold


async def test_copy_counts_characters_not_runs_and_pastes_values_as_text(
    files: Path, call: ToolCall
) -> None:
    path = files / "book.xlsx"
    rich = CellRichText(TextBlock(InlineFont(i=True), "="), "x" * 29_999)
    with closing(Workbook()) as book:
        book.worksheets[0]["A1"] = rich
        book.save(path)

    source = {"path": path.name, "sheet": "Sheet", "range": "A1"}
    limits = Limits(max_file_bytes=50_000, max_unpack_factor=1)
    before = path.read_bytes()
    message = await refused(files, limits, "copy_range", **source, at="B1")
    assert "expands to more than 50,000 bytes" in message
    assert path.read_bytes() == before

    await call("copy_range", **source, at="B1", paste="values")
    with closing(load_workbook(path, rich_text=True)) as saved:
        assert saved["Sheet"]["A1"].value == rich
        assert saved["Sheet"]["B1"].value == str(rich)
        assert saved["Sheet"]["B1"].data_type == "s"


async def test_literal_inline_text_is_not_unescaped_on_edit(
    files: Path, call: ToolCall, lazy: bool
) -> None:
    path = files / "book.xlsx"
    rich = CellRichText(TextBlock(InlineFont(b=True), "ax005F_b"), "cx005F_d")
    with closing(Workbook()) as book:
        book.worksheets[0].append(["ax005F_b", rich])
        book.save(path)

    await call("write_range", path=path.name, sheet="Sheet", at="C1", rows=[[1]])
    data = await call("read_range", path=path.name, sheet="Sheet", range="A1:C1")
    assert data["values"] == [["ax005F_b", str(rich), 1]]
    # openpyxl's own rich-text reader would strip the literal sequence again.
    sheet = ElementTree.fromstring(read_parts(path)["xl/worksheets/sheet1.xml"])
    run = sheet.find(".//{*}c[@r='B1']/{*}is/{*}r")
    assert run is not None and run.findtext("{*}t") == "ax005F_b"
    assert run.find("{*}rPr/{*}b") is not None


async def test_tables_and_pivots_use_text_for_names_and_groups(
    sample: Path, call: ToolCall, lazy: bool
) -> None:
    region = CellRichText(TextBlock(InlineFont(b=True), "Reg"), "ion")
    units = CellRichText("Uni", TextBlock(InlineFont(i=True), "ts"))
    north = CellRichText("N", TextBlock(InlineFont(b=True), "orth"))
    with closing(load_workbook(sample)) as book:
        book["Data"]["A1"] = region
        book["Data"]["C1"] = units
        book["Data"]["A2"] = north
        book.save(sample)

    for area in ("A1:B5", "A1:C5"):
        await call(
            "set_table", path=sample.name, sheet="Data", name="Sales", range=area, options={}
        )
    await call(
        "create_pivot_table",
        path=sample.name,
        source="Data!A1:C5",
        sheet="Report",
        at="A1",
        row_fields=["Region"],
        value_fields=[{"field": "Units"}],
    )
    data = await call("read_range", path=sample.name, sheet="Report", range="A2:B3")
    assert data["values"] == [["North", 17], ["South", 8]]
    with closing(load_workbook(sample, rich_text=True)) as saved:
        assert saved["Data"]["A1"].value == region
        assert saved["Data"]["C1"].value == units
        assert saved["Data"]["A2"].value == north


async def test_format_applies_the_font_to_each_run_and_keeps_the_rest(
    files: Path, call: ToolCall, lazy: bool
) -> None:
    path = files / "book.xlsx"
    red = Color(rgb="FFFF0000")
    text = CellRichText(TextBlock(InlineFont(b=True, u="single", color=red), "Big"), " text")
    with closing(Workbook()) as book:
        book.worksheets[0]["A1"] = text
        book.worksheets[0]["A2"] = text
        book.save(path)

    style = {"bold": False, "italic": True, "font_name": "Arial", "font_size": 14}
    await call("format_range", path=path.name, sheet="Sheet", range="A1", style=style)
    with closing(load_workbook(path, rich_text=True)) as saved:
        first, rest = saved["Sheet"]["A1"].value
        assert (first.text, first.font.b, first.font.i, first.font.u) == (
            "Big",
            False,
            True,
            "single",
        )
        assert (first.font.rFont, first.font.sz, first.font.color.rgb) == ("Arial", 14, red.rgb)
        assert rest == " text" and saved["Sheet"]["A1"].font.name == "Arial"
        assert saved["Sheet"]["A2"].value == text
