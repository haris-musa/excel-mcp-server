"""Preserving notes when the XML differs from openpyxl's own output."""

import re
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree
from xml.parsers import expat

import pytest
from openpyxl import load_workbook

from excel_mcp import package
from excel_mcp.errors import LimitExceededError
from excel_mcp.package import restore
from excel_mcp.package.notes import KeptNote
from excel_mcp.package.opc import free_ids
from excel_mcp.package.reader import Reader
from tests.conftest import ToolCall, lazily
from tests.package_support import copy_fixture, read_parts, relationships, write_parts

pytestmark = pytest.mark.anyio
DRAWING = "xl/drawings/vmlDrawing1.vml"
WRITTEN = "xl/drawings/commentsDrawing1.vml"
SHEET = "xl/worksheets/sheet1.xml"
EDIT = {"path": "book.xlsx", "sheet": "Input", "at": "A1", "rows": [["y"]]}


@pytest.fixture
def book(files: Path) -> Path:
    return copy_fixture(files, "excel_notes.xlsx")


async def test_nested_namespace_does_not_hide_outer_prefix(call: ToolCall, book: Path) -> None:
    parts = read_parts(book)
    parts[DRAWING] = parts[DRAWING].replace(
        b"<v:fill ", b'<v:fill xmlns:v="urn:schemas-microsoft-com:vml" '
    )
    write_parts(book, parts)
    await call("write_range", **EDIT)
    root = ElementTree.fromstring(read_parts(book)[WRITTEN])
    assert len(root.findall("{urn:schemas-microsoft-com:vml}shape")) == 3


async def test_escaped_picture_id(call: ToolCall, book: Path) -> None:
    parts = read_parts(book)
    parts[DRAWING] = parts[DRAWING].replace(b'"rId1"', b'"rId&#49;"')
    write_parts(book, parts)
    await call("write_range", **EDIT)
    saved = read_parts(book)
    assert b'o:relid="rId1"' in saved[WRITTEN]
    assert relationships(saved, WRITTEN)["rId1"][0] == "image"


async def test_round_note_and_controls_have_distinct_ids(call: ToolCall, files: Path) -> None:
    path = copy_fixture(files, "excel_controls.xlsx")
    parts = read_parts(path)
    head, _, note = parts[DRAWING].rpartition(b"<v:shape ")
    parts[DRAWING] = head + b"<v:roundrect " + note.replace(b"</v:shape>", b"</v:roundrect>")
    write_parts(path, parts)
    await call("write_range", path="book.xlsx", sheet="Data", at="H1", rows=[[1]])
    ids = re.findall(rb'(?:id|spid)="_x0000_s(\d+)"', read_parts(path)[WRITTEN])
    assert len(set(ids)) == len(ids) == 3


def test_notes_share_one_shape_type(book: Path) -> None:
    wb = load_workbook(book)
    try:
        package.capture(book, wb, 100_000)
        first, second = wb["Data"]["B2"].comment, wb["Data"]["B4"].comment
        assert isinstance(first, KeptNote) and isinstance(second, KeptNote)
        assert first.look.shape_type is second.look.shape_type
    finally:
        wb.close()


def test_note_xml_counts_towards_the_preservation_budget(book: Path) -> None:
    parts = read_parts(book)
    parts[DRAWING] = parts[DRAWING].replace(
        b"coordsize=", b'title="' + b"x" * 18000 + b'" coordsize='
    )
    write_parts(book, parts)
    wb = load_workbook(book)
    try:
        with pytest.raises(LimitExceededError):
            package.capture(book, wb, 16000)
    finally:
        wb.close()


async def test_index_picture_links_once_per_drawing(call: ToolCall, book: Path) -> None:
    parts = read_parts(book)
    parts[DRAWING] = parts[DRAWING].replace(b"<v:fill color2", b'<v:fill o:relid="rId1" color2')
    write_parts(book, parts)
    with (
        patch.object(Reader, "rels", autospec=True, side_effect=Reader.rels) as reads,
        patch.object(restore, "free_ids", wraps=free_ids) as indexes,
    ):
        await call("write_range", **EDIT)
    assert sum(c.args[1] == DRAWING for c in reads.call_args_list) == 1
    assert (
        sum(any(r.type.endswith("/image") for r in c.args[0]) for c in indexes.call_args_list) == 1
    )
    assert read_parts(book)[WRITTEN].count(b'o:relid="rId1"') == 3


def test_many_notes_need_no_per_note_parsers(book: Path) -> None:
    wb = load_workbook(book)
    try:
        with patch.object(expat, "ParserCreate", wraps=expat.ParserCreate) as parsers:
            package.capture(book, wb, 100_000)
        parts = read_parts(book)
        parts["xl/comments1.xml"] = parts["xl/comments1.xml"].replace(
            b"</commentList>",
            b'<comment ref="D7" authorId="0"><text><t>x</t></text></comment></commentList>',
        )
        write_parts(book, parts)
        with patch.object(expat, "ParserCreate", wraps=expat.ParserCreate) as more:
            package.capture(book, wb, 100_000)
        assert more.call_count == parsers.call_count
    finally:
        wb.close()


async def test_lazy_edits_keep_note_size(
    call: ToolCall, book: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    parts = read_parts(book)
    parts[SHEET] = parts[SHEET].replace(b'<row r="3"', b'<row r="3" ht="60" customHeight="1"')
    write_parts(book, parts)
    with lazily(monkeypatch):
        for _ in range(2):
            await call("write_range", **EDIT)
    assert b"2, 12, 0, 11, 7, 12, 6, 16" in read_parts(book)[WRITTEN]


@pytest.mark.parametrize("value", [b"&#49;", b"<![CDATA[1]]>", b"1<!--<x:Row>3</x:Row>-->"])
async def test_only_real_client_data_moves(call: ToolCall, book: Path, value: bytes) -> None:
    parts = read_parts(book)
    parts[DRAWING] = (
        parts[DRAWING]
        .replace(b"<x:Row>1", b"<x:Row >" + value)
        .replace(b"<x:Column>1", b"<x:Column>&#49;")
        .replace(b"2, 12, 0, 11", b"2, 12, <![CDATA[0]]>, &#49;1")
    )
    write_parts(book, parts)
    await call("insert_rows_or_columns", path="book.xlsx", sheet="Data", axis="rows", start=1)
    vml = ElementTree.fromstring(read_parts(book)[WRITTEN])
    green = vml.find('*[@fillcolor="#cfc"]')
    assert green is not None
    assert green.findtext(".//{*}Row") == "2"
    assert green.findtext(".//{*}Anchor") == "2, 12, 1, 11, 7, 12, 7, 16"


async def test_prefix_declared_on_comment_list(call: ToolCall, book: Path) -> None:
    parts = read_parts(book)
    parts["xl/comments1.xml"] = (
        parts["xl/comments1.xml"]
        .replace(
            b"<commentList>",
            b'<commentList xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        )
        .replace(b"<r>", b"<s:r>")
        .replace(b"</r>", b"</s:r>")
    )
    write_parts(book, parts)
    await call("write_range", **EDIT)
    saved = read_parts(book)["xl/comments/comment1.xml"]
    assert b"<s:r>" in saved
    ElementTree.fromstring(saved)


@pytest.mark.parametrize("at", ["B14", "XFD1048576"])
async def test_pasted_note_fits_sheet_and_skips_hidden_rows(
    call: ToolCall, book: Path, at: str
) -> None:
    parts = read_parts(book)
    hidden = b"".join(f'<row r="{row}" hidden="1"/>'.encode() for row in range(15, 1515))
    parts[SHEET] = parts[SHEET].replace(b"</sheetData>", hidden + b"</sheetData>")
    write_parts(book, parts)
    await call("copy_range", path="book.xlsx", sheet="Data", range="B2", at=at)
    root = ElementTree.fromstring(read_parts(book)[WRITTEN])
    anchor = root.findall(".//{*}Anchor")[-1]
    assert anchor.text
    left, x, top, y, right, x2, bottom, y2 = map(int, anchor.text.split(","))
    assert 0 <= left <= right < 16384 and 0 <= top <= bottom < 1048576
    assert 0 <= x2 <= 64 and 0 <= y2 <= 20
    assert (right - left) * 64 + x2 - x == 320
    visible = bottom - top - (1500 if at == "B14" else 0)
    assert round(visible * 19.2 + y2 - y) == 120
