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

from excel_mcp.config import Limits
from tests.conftest import ToolCall, error_text, server_for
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


async def test_pictures_count_towards_the_file_limit(files: Path, book: Path) -> None:
    parts = read_parts(book)
    parts["xl/media/image2.emf"] += bytes(200_000)
    write_parts(book, parts, zipfile.ZIP_DEFLATED)

    async with Client(server_for([files], limits=Limits(max_file_bytes=150_000))) as client:
        described = await client.call_tool("describe_sheet", {**BOOK, "sheet": "Data"})

    assert "carry along" in error_text(described)


COMPATIBLE = (
    'descr=""><a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt '
    'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="_x0000_s1025"/>'
    "</a:ext>"
)


@pytest.mark.parametrize(
    ("old", "new"),
    [
        ('name="Logo"', 'name="drawing/2010/slicer"'),
        ('descr="Company logo"><a:extLst>', COMPATIBLE),
    ],
)
async def test_a_picture_is_not_taken_for_a_slicer_or_control(
    call: ToolCall, book: Path, old: str, new: str
) -> None:
    _edit_drawing(book, old, new)
    await call("copy_sheet", **BOOK, sheet="Data", new_name="Copy")

    images = (await call("describe_sheet", **BOOK, sheet="Copy"))["images"]
    assert len(images) == len(NAMES) - 1  # a group is not a picture


async def test_anchors_are_read_however_they_are_written(
    call: ToolCall, files: Path, book: Path
) -> None:
    Picture.new("RGB", (80, 40), "red").save(files / "logo.png")
    await call("insert_image", **BOOK, sheet="Data", image_path="logo.png", at="A6")
    listed = (await call("describe_sheet", **BOOK, sheet="Data"))["images"]
    _edit_drawing(book, "<xdr:from>", '<xdr:from xmlns:x="urn:x">')
    _edit_drawing(book, r'<xdr:ext (cx="\d+") (cy="\d+")', r"<xdr:ext \2 \1")
    assert (await call("describe_sheet", **BOOK, sheet="Data"))["images"] == listed

    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=1, count=2)
    moved = (await call("describe_sheet", **BOOK, sheet="Data"))["images"]
    assert all(new["range"] != old["range"] for new, old in zip(moved, listed, strict=True))


def _edit_drawing(path: Path, pattern: str, replacement: str) -> None:
    parts = read_parts(path)
    drawing = "xl/drawings/drawing1.xml"
    changed = re.sub(pattern, replacement, text(parts, drawing))
    assert changed != text(parts, drawing)
    parts[drawing] = changed.encode()
    write_parts(path, parts)
