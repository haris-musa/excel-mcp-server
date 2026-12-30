"""What edits keep of the notes Excel saved (tests/fixtures/excel_notes.xlsx)."""

import re
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.comments import Comment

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


def _make_macro_book(path: Path) -> None:
    parts = read_parts(path)
    parts["xl/vbaProject.bin"] = (FIXTURES / "vbaProject.bin").read_bytes()
    types = text(parts, "[Content_Types].xml")
    types = types.replace(
        "openxmlformats-officedocument.spreadsheetml.sheet.main",
        "ms-excel.sheet.macroEnabled.main",
    )
    vba = '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'
    parts["[Content_Types].xml"] = types.replace("</Types>", vba).encode()
    write_parts(path, parts)


@pytest.mark.parametrize("name", ["book.xlsx", "book.xlsm"])
async def test_an_edit_of_another_sheet_leaves_notes_as_they_were(
    call: ToolCall, files: Path, name: str
) -> None:
    path = copy_fixture(files, "excel_notes.xlsx", name)
    if name.endswith("m"):
        _make_macro_book(path)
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


@pytest.mark.parametrize("operation", ["delete", "replace"])
@pytest.mark.parametrize("other_notes", [False, True])
async def test_macro_picture_note_is_removed_with_its_box(
    call: ToolCall, files: Path, operation: str, other_notes: bool
) -> None:
    path = copy_fixture(files, "excel_notes.xlsx", "book.xlsm")
    _make_macro_book(path)
    parts = read_parts(path)
    drawing = "xl/drawings/vmlDrawing1.vml"
    parts[drawing] = parts[drawing].replace(
        b'id="_x0000_s1026" type="#_x0000_t202"', b'id="_x0000_s1026" type="#_x0000_t62"'
    )
    write_parts(path, parts)
    if not other_notes:
        for ref in ("B2", "B6"):
            await call("delete_note", path=path.name, sheet="Data", cell=ref)
    if operation == "delete":
        await call("delete_note", path=path.name, sheet="Data", cell="B4")
    else:
        await call("set_note", path=path.name, sheet="Data", cell="B4", text="Replaced")
    saved = read_parts(path)
    assert_package_is_consistent(saved)
    drawings = [name for name in saved if name.endswith(".vml")]
    count = (2 if other_notes else 0) + (operation == "replace")
    assert sum(saved[n].count(b'ObjectType="Note"') for n in drawings) == count
    for name in drawings:
        assert b":relid=" not in saved[name]
        assert not relationships(saved, name)
    assert not any(name.startswith("xl/media/") for name in saved)
    assert saved["xl/vbaProject.bin"] == parts["xl/vbaProject.bin"]


async def test_notes_on_another_sheet_have_a_separate_block(call: ToolCall, files: Path) -> None:
    path = copy_fixture(files, "excel_controls.xlsx")
    await call("create_sheet", **BOOK, new_name="Notes", position=1)
    await call("set_note", **BOOK, sheet="Notes", cell="B2", text="Other")
    await call("write_range", **BOOK, sheet="Data", at="H1", rows=[[1]])
    saved = read_parts(path)
    for sheet, block in (("Data", 1), ("Notes", 2)):
        rels = dict(relationships(saved, sheet_part(saved, sheet)).values())
        xml = text(saved, rels["vmlDrawing"])
        assert re.search(rf'<\w+:idmap\b[^>]*data="{block}"', xml)
        ids = [int(i) for i in re.findall(r'(?:id|spid)="_x0000_s(\d+)"', xml)]
        assert {(i - 1) // 1024 for i in ids} == {block}
        if sheet == "Data":
            assert {1025, 1026} <= set(ids)


async def test_many_notes_span_whole_blocks(call: ToolCall, files: Path) -> None:
    path = files / "book.xlsx"
    wb = Workbook()
    sheet = wb.worksheets[0]
    for row in range(1, 1030):
        sheet.cell(row, 1).comment = Comment("A", "Test")
    wb.create_sheet("Other")["B2"].comment = Comment("B", "Test")
    wb.save(path)
    wb.close()
    await call("write_range", **BOOK, sheet="Other", at="A1", rows=[[1]])
    parts = read_parts(path)
    for number, blocks in [(1, "1,2"), (2, "3")]:
        xml = text(parts, f"xl/drawings/commentsDrawing{number}.vml")
        assert re.search(rf'<\w+:idmap\b[^>]*data="{blocks}"', xml)
        ids = [int(i) for i in re.findall(r'id="_x0000_s(\d+)"', xml)]
        assert len(set(ids)) == len(ids)
        assert {(i - 1) // 1024 for i in ids} == set(map(int, blocks.split(",")))


async def test_removing_last_note_releases_its_block(call: ToolCall, files: Path) -> None:
    path = copy_fixture(files, "excel_controls.xlsx")
    parts = read_parts(path)
    drawing = "xl/drawings/vmlDrawing1.vml"
    parts[drawing] = (
        parts[drawing].replace(b'data="1"', b'data="1,2"').replace(b"_x0000_s1027", b"_x0000_s2049")
    )
    write_parts(path, parts)
    await call("delete_note", **BOOK, sheet="Data", cell="D1")
    saved = read_parts(path)
    xml = text(saved, drawing)
    assert 'data="1"' in xml
    assert 'ObjectType="Note"' not in xml
    assert 'ObjectType="Checkbox"' in xml
