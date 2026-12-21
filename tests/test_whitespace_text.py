"""Text of only whitespace is marked so that Excel keeps it, on every way a sheet is written."""

from pathlib import Path
from xml.etree import ElementTree

import pytest
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

from excel_mcp import lazy_edit, xml_space
from tests.conftest import ToolCall
from tests.package_support import read_parts

pytestmark = pytest.mark.anyio
_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


@pytest.fixture(params=[False, True], ids=["whole", "lazy"])
def lazy(request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch) -> bool:
    monkeypatch.setattr(lazy_edit, "LAZY_SHEET_BYTES", 0 if request.param else 1 << 30)
    return request.param


async def test_cells_of_only_whitespace_keep_it_in_excel(
    files: Path, call: ToolCall, lazy: bool
) -> None:
    path = files / "book.xlsx"
    Workbook().save(path)
    await call(
        "write_range", path=path.name, sheet="Sheet", at="A1", rows=[[" ", "   ", " x ", "x"]]
    )
    # A later edit of another cell writes the sheet again.
    await call("write_range", path=path.name, sheet="Sheet", at="A2", rows=[[1]])

    sheet = ElementTree.fromstring(read_parts(path)["xl/worksheets/sheet1.xml"])
    marks = {
        cell.get("r"): text.get(_SPACE)
        for cell in sheet.findall(".//{*}c")
        if (text := cell.find("{*}is/{*}t")) is not None
    }
    assert marks == {"A1": "preserve", "B1": "preserve", "C1": "preserve", "D1": None}


def test_rich_text_runs_of_only_whitespace_are_marked() -> None:
    xml_space.install()
    bold, italic = TextBlock(InlineFont(b=True), "Bold"), TextBlock(InlineFont(i=True), "italic")
    tree = CellRichText(bold, " ", italic, "  ").to_tree()
    marks = [text.get(_SPACE) for text in tree.iterfind("r/t")]
    assert marks == [
        None,
        "preserve",
        None,
        "preserve",
    ]
