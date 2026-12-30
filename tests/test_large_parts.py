"""Parts of a megabyte and more are read, scanned and written in pieces."""

import io
import zipfile
from pathlib import Path
from typing import IO

import pytest
from openpyxl import Workbook
from openpyxl.worksheet._reader import WorkSheetParser

from excel_mcp.config import Settings
from excel_mcp.lazy_source import read_zip_member, split_sheet
from excel_mcp.operations.used_range import used_range_in
from excel_mcp.package.opc import CONTENT_TYPES, Package
from excel_mcp.refs import MAX_ROW
from excel_mcp.server import create_server

ROOT = b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
TYPES = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'


def _sheet(rows: int, wide_row: int, last_number: int | None = None) -> bytes:
    """Rows of a cell in B, with one in AZ as well in ``wide_row``."""
    body = []
    for row in range(1, rows + 1):
        number = last_number if last_number and row == rows else row
        wide = f'<c r="AZ{number}"><v>1</v></c>' if row == wide_row else ""
        body.append(f'<row r="{number}"><c r="B{number}"><v>{"1" * 60}</v></c>{wide}</row>')
    return ROOT + b"<sheetData>" + "".join(body).encode() + b"</sheetData></worksheet>"


@pytest.mark.parametrize("wide_row", [1, 15_000, 30_000])
def test_the_columns_of_a_large_sheet_are_found_in_every_piece(wide_row: int) -> None:
    xml = _sheet(30_000, wide_row)
    assert len(xml) > 2 << 20
    assert str(used_range_in(xml)) == "B1:AZ30000"
    split = split_sheet(xml)
    assert split
    assert split[1].columns == (2, 52)


def test_a_row_past_the_last_one_is_left_to_the_ordinary_parser() -> None:
    assert split_sheet(_sheet(3, 1, MAX_ROW))
    assert split_sheet(_sheet(3, 1, 2**32)) is None
    assert str(used_range_in(_sheet(3, 1, 2**32))) == f"B1:AZ{2**32}"


@pytest.mark.parametrize("size", [10, (1 << 20) - 1, 1 << 20, (3 << 20) + 7])
def test_a_part_is_read_whole(size: int) -> None:
    content = (b"0123456789abcdef" * (size // 16 + 1))[:size]
    archive = zipfile.ZipFile(io.BytesIO(), "w", zipfile.ZIP_DEFLATED)
    archive.writestr("part", content)
    assert read_zip_member(archive, "part") == content


def test_a_package_keeps_other_parts_as_they_are_stored() -> None:
    picture = bytes(range(256)) * 8192
    original = io.BytesIO()
    with zipfile.ZipFile(original, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(CONTENT_TYPES, TYPES)
        archive.writestr("picture.png", picture, zipfile.ZIP_STORED)
        archive.writestr("sheet.xml", b"old")
    package = Package(original.getvalue())

    def write(stream: IO[bytes]) -> None:
        stream.write(b"new ")
        stream.write(b"sheet")

    package.write_stream("sheet.xml", write)
    package.write_stream("added.xml", write)
    assert package.read("sheet.xml") == b"new sheet"
    with zipfile.ZipFile(io.BytesIO(package.to_bytes())) as saved:
        assert saved.testzip() is None
        assert saved.namelist() == [CONTENT_TYPES, "picture.png", "sheet.xml", "added.xml"]
        assert saved.read("picture.png") == picture
        assert saved.getinfo("picture.png").compress_type == zipfile.ZIP_STORED
        assert saved.read("sheet.xml") == saved.read("added.xml") == b"new sheet"


def test_opening_a_sheet_without_a_dimension_does_not_read_its_rows(tmp_path: Path) -> None:
    create_server(Settings(allowed_dirs=[tmp_path]))
    source = io.BytesIO(_sheet(30_000, 1))
    parser = WorkSheetParser(source, {})
    assert parser.parse_dimensions() is None
    assert source.tell() < 1 << 20
    book = Workbook()
    book.active["C4"] = 1  # pyright: ignore[reportOptionalSubscript]
    book.save(tmp_path / "book.xlsx")
    with (
        zipfile.ZipFile(tmp_path / "book.xlsx") as archive,
        archive.open("xl/worksheets/sheet1.xml") as part,
    ):
        parser = WorkSheetParser(part, {})
        assert parser.parse_dimensions() == (3, 4, 3, 4)
