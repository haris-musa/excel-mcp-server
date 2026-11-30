import sys
from pathlib import Path

import pytest
from mcp.client import Client
from openpyxl import Workbook

from excel_mcp.config import Settings
from excel_mcp.server import create_server

pytestmark = pytest.mark.anyio


def workbook(root: Path) -> Path:
    path = root / "sample.xlsx"
    book = Workbook()
    book.active["A1"] = "=1+1"
    book.save(path)
    return path


def server(root: Path, program: str):
    return create_server(
        Settings(allowed_dirs=[root], calculator_command=(sys.executable, "-c", program))
    )


async def test_calculator_owns_saved_formula_values(tmp_path: Path) -> None:
    path = workbook(tmp_path)
    before = path.read_bytes()
    # An independent calculator reporting 71 where the built-in engine would return 2.
    code = """
import io, sys, zipfile
src = zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read()))
with zipfile.ZipFile(sys.stdout.buffer, "w") as out:
    for name in src.namelist():
        data = src.read(name)
        if name == "xl/worksheets/sheet1.xml":
            data = data.replace(b"<v></v>", b"<v>71</v>").replace(b"<v />", b"<v>71</v>")
        out.writestr(name, data)
"""
    async with Client(server(tmp_path, code)) as client:
        result = await client.call_tool(
            "read_range", {"path": path.name, "sheet": "Sheet", "range": "A1"}
        )
        assert not result.is_error
        assert result.structured_content["values"] == [[71]]
        assert path.read_bytes() == before
        result = await client.call_tool(
            "copy_range",
            {"path": path.name, "sheet": "Sheet", "range": "A1", "at": "B1", "paste": "values"},
        )
        assert not result.is_error
        result = await client.call_tool(
            "read_range", {"path": path.name, "sheet": "Sheet", "range": "B1", "mode": "formulas"}
        )
        assert not result.is_error
        assert result.structured_content["values"] == [[71]]


@pytest.mark.parametrize(
    "program",
    [
        "raise SystemExit(1)",
        "print('not XLSX')",
        "import sys; sys.stdout.buffer.write(sys.stdin.buffer.read())",
    ],
)
async def test_calculator_failure_does_not_fall_back(tmp_path: Path, program: str) -> None:
    path = workbook(tmp_path)
    before = path.read_bytes()
    async with Client(server(tmp_path, program)) as client:
        for tool, options in [
            ("read_range", {"range": "A1"}),
            ("copy_range", {"range": "A1", "at": "B1", "paste": "values"}),
        ]:
            result = await client.call_tool(tool, {"path": path.name, "sheet": "Sheet", **options})
            assert result.is_error
            assert "configured calculator" in result.content[0].text
        assert path.read_bytes() == before


async def test_paste_values_preserves_error_type(tmp_path: Path) -> None:
    from openpyxl import load_workbook

    path = tmp_path / "types.xlsx"
    book = Workbook()
    book.active["A1"] = "=1/0"
    book.active["A2"] = '="#DIV/0!"'
    book.active["A3"] = '=""'
    book.save(path)
    async with Client(create_server(Settings(allowed_dirs=[tmp_path]))) as client:
        result = await client.call_tool(
            "copy_range",
            {"path": path.name, "sheet": "Sheet", "range": "A1:A3", "at": "B1", "paste": "values"},
        )
        assert not result.is_error, result.content
        edited = await client.call_tool(
            "write_range", {"path": path.name, "sheet": "Sheet", "at": "C3", "rows": [[123]]}
        )
        assert not edited.is_error, edited.content
    actual = load_workbook(path)
    try:
        assert actual.active["B1"].data_type == "e"
        assert actual.active["B2"].data_type == "s"
        assert actual.active["B1"].value == actual.active["B2"].value == "#DIV/0!"
        assert actual.active["B3"].data_type == "s"
        assert actual.active["B3"].value == ""
    finally:
        actual.close()
