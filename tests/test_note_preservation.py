"""What edits keep of the notes Excel saved (tests/fixtures/excel_notes.xlsx)."""

import re
from pathlib import Path

import pytest

from tests.conftest import ToolCall
from tests.package_support import (
    FIXTURES,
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
EDIT = {"sheet": "Input", "at": "A1", "rows": [["y"]]}
_BOX = re.compile(r"<(\w+:(?:shape|roundrect))\b.*?</\1>", re.S)
_PLACE = re.compile(r"<\w+:(Anchor|Row|Column)>\s*([^<]*)<")
_IDS = re.compile(r'_x0000_s\d+| xmlns:\w+="[^"]*"| o:relid="[^"]*"|<x:(?:Anchor|Row|Column)>[^<]*')


@pytest.fixture
def book(files: Path) -> Path:
    return copy_fixture(files, "excel_notes.xlsx")


def _notes(path: Path, sheet: str = "Data") -> dict[str, tuple[str, str, list[int], list[bytes]]]:
    """Each note by its text: its cell, its box without place and ids, its corners (columns, rows
    and offsets) and its pictures."""
    parts = read_parts(path)
    assert_package_is_consistent(parts)
    assert_namespaces_declared(parts)
    related = dict(relationships(parts, sheet_part(parts, sheet)).values())
    boxes = {}
    vml = text(parts, related["vmlDrawing"]).replace("'", '"')
    for box in _BOX.finditer(vml):
        place = dict(_PLACE.findall(box[0]))
        rels = relationships(parts, related["vmlDrawing"])
        pictures = [parts[rels[i][1]] for i in re.findall(r'o:relid="([^"]*)"', box[0])]
        corners = [int(number) for number in place.get("Anchor", "0").split(",")]
        for shape_type in re.findall(r'\btype="#(\w+)"', box[0]):
            assert re.search(rf'<\w+:shapetype\b[^>]*\bid="{shape_type}"', vml)
        cell = f"{'ABCDEFGH'[int(place['Column'])]}{int(place['Row']) + 1}"
        boxes[cell] = (_IDS.sub("", box[0]), corners, pictures)
    comments = re.findall(
        r'<comment ref="(\w+)".*?(<text>.*?</text>)', text(parts, related["comments"])
    )
    assert len(comments) == len(boxes) == vml.count('ObjectType="Note"')
    return {xml: (cell, *boxes[cell]) for cell, xml in comments}


@pytest.mark.parametrize("name", ["book.xlsx", "book.xlsm"])
async def test_an_edit_of_another_sheet_leaves_notes_as_they_were(
    call: ToolCall, files: Path, name: str
) -> None:
    path = copy_fixture(files, "excel_notes.xlsx", name)
    if name.endswith("m"):
        parts = read_parts(path)
        parts["xl/vbaProject.bin"] = (FIXTURES / "vbaProject.bin").read_bytes()
        types = text(parts, "[Content_Types].xml")
        types = types.replace(
            "openxmlformats-officedocument.spreadsheetml.sheet.main",
            "ms-excel.sheet.macroEnabled.main",
        )
        vba = (
            '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'
        )
        parts["[Content_Types].xml"] = types.replace("</Types>", vba).encode()
        write_parts(path, parts)
    before = _notes(path)
    assert [cell for cell, *_ in before.values()] == ["B2", "B4", "B6"]

    for _ in range(2):
        await call("write_range", path=name, **EDIT)

    assert _notes(path) == before


async def test_a_box_moves_with_its_cell_and_keeps_its_size(call: ToolCall, book: Path) -> None:
    before = _notes(book)

    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=1, count=2)
    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="columns", start=2)
    await call(
        "set_sheet_layout",
        **BOOK,
        sheet="Data",
        layout={"column_widths_chars": dict.fromkeys("DEF", 2.71)},
    )

    corners = {}
    for xml, (cell, box, place, pictures) in _notes(book).items():
        old_cell, *look, _, old_pictures = before[xml]
        assert (cell, box, pictures) == (f"C{int(old_cell[1:]) + 2}", *look, old_pictures)
        corners[cell] = place
    # The first two reach over more of the narrow columns, as in Excel.
    assert corners == {
        "C4": [3, 12, 2, 11, 10, 19, 8, 16],
        "C6": [3, 12, 4, 11, 7, 25, 8, 15],
        "C8": [6, 26, 8, 18, 8, 32, 13, 3],
    }


async def test_the_look_of_a_note_follows_a_sort_and_a_copy(call: ToolCall, book: Path) -> None:
    before = {xml: (box, pictures) for xml, (_, box, _, pictures) in _notes(book).items()}

    await call(
        "sort_range",
        **BOOK,
        sheet="Data",
        range="A1:B8",
        sort_by=[{"column": "A"}],
        has_header=False,
    )
    await call("copy_sheet", **BOOK, sheet="Data", new_name="Copy")

    for sheet in ("Data", "Copy"):
        after = _notes(book, sheet)
        assert [cell for cell, *_ in after.values()] == ["B1", "B3", "B5"]
        assert {xml: (box, pictures) for xml, (_, box, _, pictures) in after.items()} == before


async def test_a_note_written_by_a_tool_gets_a_plain_box_that_lasts(
    call: ToolCall, book: Path
) -> None:
    await call("set_note", **BOOK, sheet="Data", cell="B2", text="New " * 100)
    await call("delete_note", **BOOK, sheet="Data", cell="B4")
    first = read_parts(book)["xl/drawings/commentsDrawing1.vml"]
    assert first.count(b'ObjectType="Note"') == 2
    assert b"width:300px;height:180px" in first and b"#cfc" not in first

    await call("write_range", **BOOK, **EDIT)

    assert b"width:300px;height:180px" in read_parts(book)["xl/drawings/commentsDrawing1.vml"]


@pytest.mark.parametrize(
    ("part", "old", "new"),
    [
        ("xl/comments1.xml", rb"<text>.*?</text>", b"<text><r><t></t></r></text>"),
        ("xl/comments1.xml", rb"<text>.*?</text>", b"<text/>"),
        ("xl/drawings/vmlDrawing1.vml", rb"<x:Anchor>[^<]*", b"<x:Anchor>1, 2, 3.5, 4"),
        ("xl/drawings/vmlDrawing1.vml", rb"<x:Row>[^<]*", b"<x:Row>one"),
    ],
    ids=["empty run", "no text", "short anchor", "no row"],
)
async def test_unusual_notes_do_not_damage_the_file(
    call: ToolCall, book: Path, part: str, old: bytes, new: bytes
) -> None:
    parts = read_parts(book)
    parts[part] = re.sub(old, new, parts[part], flags=re.S)
    write_parts(book, parts)

    for _ in range(2):
        await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=1)

    parts = read_parts(book)
    assert_namespaces_declared(parts)
    assert parts["xl/comments/comment1.xml"].count(b"</comment>") == 3
    assert parts["xl/drawings/commentsDrawing1.vml"].count(b'ObjectType="Note"') == 3
