"""Edits that would grow a workbook past what the server accepts are refused."""

import zipfile
from pathlib import Path
from typing import cast

import pytest
from mcp import Client
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from PIL import Image

from excel_mcp.config import Limits
from tests.conftest import ToolCall, error_text, server_for

pytestmark = pytest.mark.anyio


async def _error(files: Path, limits: Limits, tool: str, **arguments: object) -> str:
    async with Client(server_for([files], limits=limits)) as client:
        result = await client.call_tool(tool, arguments)
    assert result.is_error
    return error_text(result)


async def test_copy_sheet_refuses_sheets_with_too_many_cells(sample: Path, files: Path) -> None:
    message = await _error(
        files,
        Limits(max_copy_cells=10),
        "copy_sheet",
        path="sales.xlsx",
        sheet="Data",
        new_name="C",
    )
    assert "20 cells; at most 10" in message
    assert load_workbook(sample).sheetnames == ["Data", "Report"]


async def test_edits_that_make_the_file_too_large_leave_it_unchanged(
    sample: Path, files: Path
) -> None:
    Image.effect_noise((300, 300), 90).convert("RGB").save(files / "noise.png")
    before = sample.read_bytes()
    message = await _error(
        files,
        Limits(max_file_bytes=len(before) + 1000),
        "insert_image",
        path="sales.xlsx",
        sheet="Report",
        image_path="noise.png",
        at="A1",
    )
    assert "limit is" in message
    assert sample.read_bytes() == before


def _zip_bomb(path: Path, megabytes: int) -> None:
    """A workbook whose sheet is mostly spaces: tiny on disk, huge when unpacked."""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        with archive.open("xl/worksheets/sheet1.xml", "w", force_zip64=True) as sheet:
            for _ in range(megabytes):
                sheet.write(b" " * (1 << 20))


@pytest.mark.parametrize(
    ("tool", "arguments"),
    [
        ("describe_workbook", {}),
        ("read_range", {"sheet": "S"}),
        ("write_range", {"sheet": "S", "at": "A1", "rows": [[1]]}),
    ],
)
async def test_a_zip_bomb_already_on_disk_is_refused_before_it_is_read(
    files: Path, tool: str, arguments: dict[str, object]
) -> None:
    _zip_bomb(files / "bomb.xlsx", 50)
    message = await _error(files, Limits(), tool, path="bomb.xlsx", **arguments)
    assert "safety limit" in message
    assert "compressed too densely" in message


async def test_an_oversized_unpacked_workbook_names_the_flag_that_raises_the_limit(
    files: Path,
) -> None:
    _zip_bomb(files / "big.xlsx", 3)
    limits = Limits(max_file_bytes=1 << 20, max_unpack_factor=1, max_compression_ratio=10**6)
    message = await _error(files, limits, "describe_workbook", path="big.xlsx")
    assert "--max-file-mb" in message


async def test_a_pivot_source_over_the_limit_names_the_option_that_raises_it(
    sample: Path, files: Path
) -> None:
    message = await _error(
        files,
        Limits(max_pivot_source_cells=10),
        "create_pivot_table",
        path="sales.xlsx",
        sheet="Report",
        at="A3",
        source="Data!A1:D5",
        row_fields=["Region"],
        value_fields=[{"field": "Units"}],
    )
    assert "20 cells; PivotTables can read at most 10" in message
    assert "--max-pivot-cells" in message
    assert not load_workbook(sample)["Report"]._pivots  # pyright: ignore[reportAttributeAccessIssue]


async def test_a_row_past_the_last_one_is_not_reached(call: ToolCall, files: Path) -> None:
    """The gap before such a row held a reader up for hours, though no sheet has the row."""
    book = Workbook()
    sheet = cast(Worksheet, book.active)
    sheet["A1"], sheet["A2"] = 1, 2
    book.save(files / "book.xlsx")
    with (
        zipfile.ZipFile(files / "book.xlsx") as source,
        zipfile.ZipFile(files / "far.xlsx", "w") as far,
    ):
        for name in source.namelist():
            xml = source.read(name)
            if name == "xl/worksheets/sheet1.xml":
                assert b'<row r="2"><c r="A2"' in xml
                xml = xml.replace(b'<row r="2"><c r="A2"', b'<row r="3000000"><c')
            far.writestr(name, xml)
    result = await call("read_range", path="far.xlsx", sheet="Sheet")
    assert result["range"] == "A1"
    assert result["values"] == [[1]]
