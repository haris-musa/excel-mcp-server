"""A worksheet's drawing is painted in anchor order, back to front."""

import re
from pathlib import Path
from xml.etree import ElementTree

import pytest

from tests.conftest import ToolCall
from tests.package_support import (
    assert_package_is_consistent,
    copy_fixture,
    read_parts,
    relationships,
    sheet_part,
    write_parts,
)

pytestmark = pytest.mark.anyio
DATA = {"path": "book.xlsx", "sheet": "Data"}
ORDER = [
    "Picture 7",
    "Waterfall",
    "Note box",
    "ClassicChart",
    "Histogram",
    "Rect",
    "Treemap",
    "Funnel",
]


def _order(book: Path, sheet: str = "Data") -> list[str]:
    parts = read_parts(book)
    assert_package_is_consistent(parts)
    rels = relationships(parts, sheet_part(parts, sheet))
    drawing = next(target for kind, target in rels.values() if kind == "drawing")
    shapes = [next(a.iterfind(".//{*}cNvPr")) for a in ElementTree.fromstring(parts[drawing])]
    assert len({shape.attrib["id"] for shape in shapes}) == len(shapes)
    return [shape.attrib["name"] for shape in shapes]


@pytest.fixture
def mixed(files: Path) -> Path:
    """Move a picture, a chart and a text box behind the ordinary chart."""
    book = copy_fixture(files, "excel_chartex.xlsx")
    parts = read_parts(book)
    name = "xl/drawings/drawing1.xml"
    xml = parts[name]
    anchors = re.findall(rb"<xdr:twoCellAnchor\b[^>]*>.*?</xdr:twoCellAnchor>", xml, re.S)
    ordered = b"".join(anchors[i] for i in (5, 1, 6, 0, 2, 7, 3, 4))
    parts[name] = xml.replace(b"".join(anchors), ordered)
    write_parts(book, parts)
    assert _order(book) == ORDER
    return book


async def test_edit_and_copy_keep_drawing_order(call: ToolCall, mixed: Path) -> None:
    await call("write_range", **DATA, at="Z1", rows=[[1]])
    assert _order(mixed) == ORDER
    for axis in ("rows", "columns"):
        await call("insert_rows_or_columns", **DATA, axis=axis, start=1)
        assert _order(mixed) == ORDER
    await call("copy_sheet", **DATA, new_name="Copy")
    assert _order(mixed, "Copy") == ORDER


@pytest.mark.parametrize("old", ["ClassicChart", "Waterfall"])
@pytest.mark.parametrize("kind", ["line", "funnel"])
async def test_replacement_keeps_its_layer_then_deletion_closes_the_gap(
    call: ToolCall, mixed: Path, old: str, kind: str
) -> None:
    await call(
        "create_chart", **DATA, at="F2", chart_type=kind, source="A1:B5", replace=old, name="New"
    )
    assert _order(mixed) == ["New" if name == old else name for name in ORDER]
    await call("delete_chart", **DATA, name="New")
    assert _order(mixed) == [name for name in ORDER if name != old]


async def test_new_chart_sits_above_a_group_and_other_shapes(call: ToolCall, files: Path) -> None:
    book = copy_fixture(files, "excel_shapes.xlsx")
    before = _order(book)
    assert "Group" in before
    await call("create_chart", **DATA, at="B3", chart_type="line", source="A1:B5", name="New")
    assert _order(book) == [*before, "New"]
    await call("copy_sheet", **DATA, new_name="Copy")
    assert _order(book, "Copy") == [*before, "New"]


async def test_one_and_two_cell_charts_keep_their_places(call: ToolCall, mixed: Path) -> None:
    await call("create_chart", **DATA, at="F2", chart_type="line", source="A1:B5", name="Top")
    await call(
        "create_chart", **DATA, at="B2", chart_type="column", source="A1:B5", replace="Waterfall"
    )
    await call("copy_sheet", **DATA, new_name="Copy")
    assert _order(mixed, "Copy") == [*ORDER, "Top"]
    await call("delete_image", **DATA, name="Picture 7")
    await call("delete_chart", **DATA, name="Waterfall")
    assert _order(mixed) == [*ORDER[2:], "Top"]


async def test_copied_slicers_stay_behind_the_chart(call: ToolCall, files: Path) -> None:
    book = copy_fixture(files, "excel_slicers.xlsx")
    await call("create_chart", **DATA, at="B3", chart_type="line", source="C1:D5", name="New")
    await call("copy_sheet", **DATA, new_name="Copy")
    assert _order(book) == ["Region", "Region 1", "New"]
    assert _order(book, "Copy") == ["Region 2", "Region 3", "New"]
    copied = await call("describe_sheet", path="book.xlsx", sheet="Copy")
    assert len(copied["slicers"]) == 2
    assert all(s.get("range") for s in copied["slicers"])


async def test_an_unmatched_chart_does_not_shift_other_objects(
    call_error: ToolCall, mixed: Path
) -> None:
    parts = read_parts(mixed)
    name = "xl/drawings/drawing1.xml"
    parts[name] = re.sub(rb"<c:chart\b[^>]*/>", b"", parts[name], count=1)
    write_parts(mixed, parts)
    before = mixed.read_bytes()
    message = await call_error("write_range", **DATA, at="Z1", rows=[[1]])
    assert "Cannot match all charts" in message
    assert mixed.read_bytes() == before
