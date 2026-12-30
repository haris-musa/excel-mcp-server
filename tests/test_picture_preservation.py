"""What edits keep of the pictures Excel saved (tests/fixtures/excel_pictures.xlsx)."""

import io
import re
import zipfile
from pathlib import Path

import pytest
from mcp import Client
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image
from PIL import Image as Picture

from excel_mcp.config import Limits, Settings
from excel_mcp.server import create_server
from tests.conftest import ToolCall
from tests.package_support import (
    assert_namespaces_declared,
    assert_package_is_consistent,
    copy_fixture,
    read_parts,
    relationships,
    sheet_part,
    text,
    write_parts,
)

pytestmark = pytest.mark.anyio

BOOK = {"path": "book.xlsx"}
NAMES = ["Logo", "Web", "Place", "Drawing", "Icon", "Badge"]
_ANCHOR = re.compile(r"<xdr:(twoCell|oneCell)Anchor\b.*?</xdr:\1Anchor>", re.S)
_IDS = re.compile(r' xmlns:\w+="[^"]*"|\br:\w+="rId\d+"|\bid="\{[^"]*"')
_ROW = re.compile(r"(?<=<xdr:row>)\d+")


@pytest.fixture
def book(files: Path) -> Path:
    return copy_fixture(files, "excel_pictures.xlsx")


def _shapes(path: Path, sheet: str = "Data") -> dict[str, tuple[str, list[bytes | str]]]:
    """The XML of each shape without its ids, and the pictures and addresses the ids stand for."""
    parts = read_parts(path)
    rels = relationships(parts, sheet_part(parts, sheet))
    drawing = next(target for kind, target in rels.values() if kind == "drawing")
    related = relationships(parts, drawing)
    shapes = {}
    for anchor in _ANCHOR.finditer(text(parts, drawing)):
        targets = [related[i][1] for i in re.findall(r'\br:\w+="(rId\d+)"', anchor[0])]
        name = re.findall(r'cNvPr id="\d+" name="([^"]*)"', anchor[0])[0]
        assert name not in shapes
        shapes[name] = (_IDS.sub("", anchor[0]), [parts.get(t, t) for t in targets])
    assert_package_is_consistent(parts)
    assert_namespaces_declared(parts)
    return shapes


async def test_an_edit_of_another_sheet_leaves_pictures_as_they_were(
    call: ToolCall, book: Path
) -> None:
    before = _shapes(book)
    assert list(before) == NAMES
    assert "effectLst" in before["Logo"][0]
    assert "https://example.com/" in before["Web"][1] and "#Input!A1" in before["Place"][1]

    for cell in ("A1", "A2"):
        await call("write_range", **BOOK, sheet="Input", at=cell, rows=[["y"]])

    assert _shapes(book) == before


async def test_pictures_are_copied_with_their_sheet(call: ToolCall, book: Path) -> None:
    await call("copy_sheet", **BOOK, sheet="Data", new_name="Copy")

    assert _shapes(book, "Copy") == _shapes(book, "Data")
    assert sum(name.startswith("xl/media/") for name in read_parts(book)) == 4


async def test_pictures_move_with_inserted_rows(call: ToolCall, book: Path) -> None:
    before = _shapes(book)

    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=1, count=2)

    for name, (xml, targets) in _shapes(book).items():
        moved = _ROW.sub(lambda row: str(int(row[0]) + 2), before[name][0])
        assert (xml, targets) == (moved, before[name][1])


async def test_a_deleted_picture_takes_only_its_own_file_along(call: ToolCall, book: Path) -> None:
    before = _shapes(book)
    listed = (await call("describe_sheet", **BOOK, sheet="Data"))["images"]
    assert [image["name"] for image in listed] == NAMES[:-1]  # a group is not a picture

    for name in ("Web", "Drawing"):
        await call("delete_image", **BOOK, sheet="Data", name=name)

    assert _shapes(book) == {n: s for n, s in before.items() if n not in ("Web", "Drawing")}
    media = [name for name in read_parts(book) if name.startswith("xl/media/")]
    assert sorted(name.rpartition(".")[2] for name in media) == ["png", "png", "svg"]


async def test_a_new_picture_goes_on_top(call: ToolCall, files: Path, book: Path) -> None:
    before = _shapes(book)
    Picture.new("RGB", (8, 8), "red").save(files / "logo.png")

    placed = await call("insert_image", **BOOK, sheet="Data", image_path="logo.png", at="A6")

    after = _shapes(book)
    assert list(after) == [*NAMES, placed["name"]]
    assert {name: after[name] for name in NAMES} == before


async def test_pictures_written_by_openpyxl_are_kept(call: ToolCall, files: Path) -> None:
    """Their drawing has no prefix for its own elements."""
    picture = io.BytesIO()
    Picture.new("RGB", (8, 8), "red").save(picture, "PNG")
    data = picture.getvalue()
    workbook = Workbook()
    workbook.worksheets[0].add_image(Image(io.BytesIO(data)), "B2")
    workbook.save(files / "book.xlsx")

    await call("write_range", **BOOK, sheet="Sheet", at="A1", rows=[["y"]])

    assert_namespaces_declared(read_parts(files / "book.xlsx"))
    (kept,) = load_workbook(files / "book.xlsx").worksheets[0]._images  # pyright: ignore[reportAttributeAccessIssue]
    assert kept.ref.getvalue() == data


@pytest.mark.parametrize("counted", [True, False])
async def test_only_pictures_openpyxl_reads_are_left_out_of_the_file_limit(
    files: Path, book: Path, counted: bool
) -> None:
    """Those count as cells. It does not read a part whose relationship is not one to an image."""
    rels = "xl/drawings/_rels/drawing1.xml.rels"
    parts = read_parts(book)
    parts["xl/media/image2.emf"] += bytes(200_000)
    if not counted:
        parts[rels] = re.sub(rb'/image(?=" Target="[^"]*emf")', b"/package", parts[rels])
    write_parts(book, parts, zipfile.ZIP_DEFLATED)
    limits = Limits(max_file_bytes=150_000)

    async with Client(create_server(Settings(allowed_dirs=[files], limits=limits))) as client:
        described = await client.call_tool("describe_sheet", {**BOOK, "sheet": "Data"})
        cell = {"sheet": "Input", "at": "A1", "rows": [["y"]]}
        written = await client.call_tool("write_range", {**BOOK, **cell})

    assert described.is_error == written.is_error == (not counted)
    assert parts["xl/media/image2.emf"] in read_parts(book).values()
