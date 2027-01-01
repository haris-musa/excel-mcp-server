"""What edits keep of the charts Excel saved (tests/fixtures/excel_charts.xlsx)."""

import re
import shutil
import zipfile
from collections.abc import Callable
from pathlib import Path

import pytest
from mcp import Client
from PIL import Image

from excel_mcp.config import Limits, Settings
from excel_mcp.server import create_server
from tests.conftest import ToolCall
from tests.package_builders import wrap_chart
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
_FRAME = re.compile(r'cNvPr\b[^>]*?\bname="([^"]*)".*?<(?:c:)?chart\b[^>]*?:id="([^"]*)"', re.S)
_TEXT_LINK = re.compile(r'textlink="([^"]*)"')
_REFERENCE = re.compile(r"<(c:f|c15:f|c15:sqref)>([^<]*)</")


@pytest.fixture
def book(files: Path) -> Path:
    return copy_fixture(files, "excel_charts.xlsx")


def _drawing(parts: dict[str, bytes], sheet: str) -> str:
    rels = relationships(parts, sheet_part(parts, sheet)).values()
    return next(target for kind, target in rels if kind == "drawing")


def _chart_parts(parts: dict[str, bytes], sheet: str) -> list[str]:
    """The parts of the charts of a sheet, in the order of its drawing."""
    drawing = _drawing(parts, sheet)
    targets = relationships(parts, drawing)
    return [targets[rel_id][1] for _, rel_id in _FRAME.findall(text(parts, drawing))]


def _with_related(parts: dict[str, bytes], chart: str) -> tuple[str, dict[str, bytes]]:
    """A chart's XML and the parts it uses, by the id its XML has for them."""
    related = relationships(parts, chart).items()
    return text(parts, chart), {rel_id: parts[target] for rel_id, (_, target) in related}


def _text_box_cell(parts: dict[str, bytes], sheet: str) -> str:
    """The cell shown by the text box on the filtered chart."""
    related = relationships(parts, _chart_parts(parts, sheet)[1]).values()
    shapes = next(target for kind, target in related if kind == "chartUserShapes")
    found = _TEXT_LINK.search(text(parts, shapes))
    assert found
    return found[1]


def _references(parts: dict[str, bytes], sheet: str) -> list[set[str]]:
    charts = _chart_parts(parts, sheet)
    return [{ref for _, ref in _REFERENCE.findall(text(parts, chart))} for chart in charts]


async def test_an_edit_of_another_sheet_leaves_charts_as_they_were(
    call: ToolCall, book: Path
) -> None:
    before = read_parts(book)

    await call("write_range", **BOOK, sheet="Input", at="A1", rows=[["y"]])
    await call("write_range", **BOOK, sheet="Input", at="A2", rows=[["z"]])

    after = read_parts(book)
    for sheet, count in (("Data", 3), ("Trend", 1)):
        old, new = _chart_parts(before, sheet), _chart_parts(after, sheet)
        assert len(old) == len(new) == count
        for was, now in zip(old, new, strict=True):
            assert _with_related(after, now) == _with_related(before, was)
    assert_package_is_consistent(after)
    assert_namespaces_declared(after)


async def test_a_chart_inside_alternate_content_survives_an_edit(
    call: ToolCall, book: Path
) -> None:
    before = read_parts(book)
    _change_part(book, _drawing(before, "Data"), wrap_chart)

    await call("write_range", **BOOK, sheet="Input", at="A1", rows=[["y"]])
    after = read_parts(book)
    assert [_with_related(after, c) for c in _chart_parts(after, "Data")] == [
        _with_related(before, c) for c in _chart_parts(before, "Data")
    ]
    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=3, count=2)
    assert "Data!$D$2:$D$7" in _references(read_parts(book), "Data")[0]


def _grouped(drawing: bytes) -> bytes:
    """Each chart in a group of its own, as Excel groups it with a shape."""
    group = (
        rb'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="99" name="Group"/><xdr:cNvGrpSpPr/>'
        rb"</xdr:nvGrpSpPr><xdr:grpSpPr/>\g<0></xdr:grpSp>"
    )
    return re.sub(rb"<xdr:graphicFrame\b.*?</xdr:graphicFrame>", group, drawing, flags=re.S)


async def test_a_grouped_chart_follows_its_cells_like_any_other(call: ToolCall, book: Path) -> None:
    grouped = book.with_name("grouped.xlsx")
    shutil.copy(book, grouped)
    _change_part(grouped, _drawing(read_parts(book), "Data"), _grouped)

    for path in ("book.xlsx", "grouped.xlsx"):
        await call("insert_rows_or_columns", path=path, sheet="Data", axis="rows", start=3, count=2)
        await call("copy_sheet", path=path, sheet="Data", new_name="Copy")
        await call("rename_sheet", path=path, sheet="Data", new_name="Facts")

    expected, found = read_parts(book), read_parts(grouped)
    for sheet in ("Facts", "Copy"):
        assert _references(found, sheet) == _references(expected, sheet)
    assert not any("Facts" in ref for ref in _references(found, "Copy")[0])
    styles = [
        target
        for sheet in ("Facts", "Copy")
        for chart in _chart_parts(found, sheet)
        for kind, target in relationships(found, chart).values()
        if kind == "chartStyle"
    ]
    assert styles
    assert len(set(styles)) == len(styles)
    assert_package_is_consistent(found)


@pytest.mark.parametrize("source", ["Data", "Input"])
async def test_a_copied_sheet_of_grouped_charts_shares_no_part_with_the_original(
    call: ToolCall, book: Path, source: str
) -> None:
    """With data on another sheet, the copy of a chart is the same as the original."""
    _change_part(book, _drawing(read_parts(book), "Data"), _grouped)
    if source == "Input":
        for chart in _chart_parts(read_parts(book), "Data"):
            _change_part(book, chart, lambda xml: xml.replace(b">Data!", b">Input!"))

    await call("copy_sheet", **BOOK, sheet="Data", new_name="Copy")

    parts = read_parts(book)
    drawings = [_drawing(parts, sheet) for sheet in ("Data", "Copy")]
    charts = [chart for sheet in ("Data", "Copy") for chart in _chart_parts(parts, sheet)]
    shapes = [
        target
        for chart in charts
        for kind, target in relationships(parts, chart).values()
        if kind == "chartUserShapes"
    ]
    assert shapes
    used = [*drawings, *charts, *shapes]
    assert len(set(used)) == len(used)
    if source == "Data":
        assert _text_box_cell(parts, "Copy") == "'Copy'!$E$1"


async def test_references_of_labels_and_filtered_series_follow_an_insertion(
    call: ToolCall, book: Path
) -> None:
    before = read_parts(book)

    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=3, count=2)

    after = read_parts(book)
    labels, filtered, _ = _references(after, "Data")
    assert labels == {"Data!$B$1", "Data!$A$2:$A$7", "Data!$B$2:$B$7", "Data!$D$2:$D$7"}
    assert "Data!$C$2:$C$7" in filtered  # the hidden series
    assert _references(after, "Trend")[0] >= {"Data!$B$2:$B$7", "Data!$C$2:$C$7"}
    for sheet in ("Data", "Trend"):
        for was, now in zip(_chart_parts(before, sheet), _chart_parts(after, sheet), strict=True):
            assert _REFERENCE.sub("", text(after, now)) == _REFERENCE.sub("", text(before, was))


async def test_a_text_box_keeps_showing_its_cell(call: ToolCall, book: Path) -> None:
    assert _text_box_cell(read_parts(book), "Data") == "Data!$E$1"

    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="columns", start=2)
    await call("copy_sheet", **BOOK, sheet="Data", new_name="Copy")
    await call("rename_sheet", **BOOK, sheet="Data", new_name="Q1 & Q2")
    parts = read_parts(book)
    assert _text_box_cell(parts, "Q1 &amp; Q2") == "'Q1 &amp; Q2'!$F$1"
    assert _text_box_cell(parts, "Copy") == "'Copy'!$F$1"

    await call("delete_rows_or_columns", **BOOK, sheet="Copy", axis="columns", start=6)
    assert _text_box_cell(read_parts(book), "Copy") == "'Copy'!#REF!"


async def test_large_charts_do_not_stop_reads_and_edits(files: Path, book: Path) -> None:
    parts = read_parts(book)
    chart = _chart_parts(parts, "Data")[0]
    padding = b"<!--" + b"x" * 200_000 + b"--></c:chartSpace>"
    parts[chart] = parts[chart].replace(b"</c:chartSpace>", padding)
    write_parts(book, parts, zipfile.ZIP_DEFLATED)
    limits = Limits(max_file_bytes=150_000)

    async with Client(create_server(Settings(allowed_dirs=[files], limits=limits))) as client:
        described = await client.call_tool("describe_sheet", {**BOOK, "sheet": "Data"})
        cell = {"sheet": "Input", "at": "A1", "rows": [["y"]]}
        written = await client.call_tool("write_range", {**BOOK, **cell})

    assert not described.is_error and not written.is_error
    after = read_parts(book)
    assert after[_chart_parts(after, "Data")[0]] == parts[chart]


async def test_references_follow_a_rename_that_needs_escaping(call: ToolCall, book: Path) -> None:
    await call("rename_sheet", **BOOK, sheet="Data", new_name="Q1 & Q2")

    parts = read_parts(book)
    for sheet in ("Q1 &amp; Q2", "Trend"):
        for references in _references(parts, sheet):
            assert all(ref.startswith("'Q1 &amp; Q2'!") for ref in references)


async def test_charts_of_a_copied_sheet_have_their_own_parts(call: ToolCall, book: Path) -> None:
    await call("copy_sheet", **BOOK, sheet="Data", new_name="Copy")

    parts = read_parts(book)
    originals, copies = _chart_parts(parts, "Data"), _chart_parts(parts, "Copy")
    for original, copied in zip(originals, copies, strict=True):
        (xml, used), (copied_xml, copied_used) = (
            _with_related(parts, chart) for chart in (original, copied)
        )
        assert copied_xml == xml.replace("Data!", "'Copy'!")
        assert copied_used == {i: d.replace(b"Data!", b"'Copy'!") for i, d in used.items()}
    # Excel does not open a file in which two charts share a style.
    related = [t for c in originals + copies for _, t in relationships(parts, c).values()]
    assert len(related) == len(set(related)) == 14
    assert_package_is_consistent(parts)


def _change_part(book: Path, name: str, change: Callable[[bytes], bytes]) -> None:
    parts = read_parts(book)
    changed = change(parts[name])
    assert changed != parts[name]
    write_parts(book, {**parts, name: changed}, zipfile.ZIP_DEFLATED)


@pytest.mark.parametrize(
    "change",
    [
        lambda xml: xml.replace(b"</c:f>", b"</c:f >"),
        lambda xml: re.sub(rb"<c:f>([^<]*)<", rb"<c:f><![CDATA[\1]]><", xml),
        lambda xml: xml.decode().replace("UTF-8", "UTF-16").encode("utf-16"),
    ],
    ids=["space", "cdata", "utf-16"],
)
async def test_references_are_found_however_the_xml_is_written(
    call: ToolCall, book: Path, change: Callable[[bytes], bytes]
) -> None:
    _change_part(book, _chart_parts(read_parts(book), "Data")[0], change)

    await call("rename_sheet", **BOOK, sheet="Data", new_name="New")

    parts = read_parts(book)
    xml = text(parts, _chart_parts(parts, "New")[0])
    assert "New!$B$2:$B$5" in xml
    assert "Data!" not in xml


async def test_text_that_looks_like_a_reference_stays(call: ToolCall, book: Path) -> None:
    parts = read_parts(book)
    chart = _chart_parts(parts, "Data")[1]
    related = relationships(parts, chart).values()
    shapes = next(target for kind, target in related if kind == "chartUserShapes")
    typed = b'<a:t>textlink="Data!A1"</a:t>'
    end = b"</c:chartSpace>"
    comment = b"<!-- <c:f>Data!A1</c:f>" + b"<c:f " * 50_000 + b"-->"
    _change_part(book, shapes, lambda xml: re.sub(rb"<a:t>[^<]*</a:t>", typed, xml))
    _change_part(book, chart, lambda xml: xml.replace(end, comment + end))

    await call("rename_sheet", **BOOK, sheet="Data", new_name="New")

    parts = read_parts(book)
    assert typed in b"".join(parts.values())
    assert comment in parts[_chart_parts(parts, "New")[1]]
    assert _text_box_cell(parts, "New") == "New!$E$1"


async def test_charts_that_share_parts_get_their_own(call: ToolCall, book: Path) -> None:
    parts = read_parts(book)
    first, second, _ = _chart_parts(parts, "Data")
    rels = "xl/charts/_rels/{}.rels"
    shared = parts[rels.format(second.rpartition("/")[2])]
    _change_part(book, rels.format(first.rpartition("/")[2]), lambda _: shared)

    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="columns", start=2)

    parts = read_parts(book)
    assert _text_box_cell(parts, "Data") == "Data!$F$1"
    used = [t for c in _chart_parts(parts, "Data") for _, t in relationships(parts, c).values()]
    assert len(used) == len(set(used))


async def test_a_copied_chart_cannot_gain_a_reference_the_server_refuses(
    call: ToolCall, call_error: ToolCall, book: Path
) -> None:
    chart = _chart_parts(read_parts(book), "Data")[0]
    outside = b"Data!$D$2+[1]Other!$D$5<"
    _change_part(book, chart, lambda xml: xml.replace(b"Data!$D$2:$D$5<", outside))

    assert "other workbooks" in await call_error(
        "copy_sheet", **BOOK, sheet="Data", new_name="Copy"
    )


_SHAPE = (
    '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9525" cy="9525"/><xdr:sp><xdr:nvSpPr>'
    '<xdr:cNvPr id="90" name="Shape"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>{shape}</xdr:spPr>'
    "<xdr:txBody><a:bodyPr/><a:p><a:pPr>{paragraph}</a:pPr></a:p></xdr:txBody></xdr:sp>"
    "<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"
)
_BEVEL = "<a:sp3d><a:bevelT/></a:sp3d>"
_TABS = '<a:tabLst><a:tab pos="9525" algn="l"/></a:tabLst>'
_COLOR = '<a:srgbClr val="000000"/>'


async def _assert_an_edit_keeps_the_charts(call: ToolCall, book: Path) -> None:
    before = read_parts(book)
    await call("write_range", **BOOK, sheet="Input", at="A1", rows=[["y"]])
    after = read_parts(book)
    charts = [[parts[c] for c in _chart_parts(parts, "Data")] for parts in (before, after)]
    assert charts[0] == charts[1] and len(charts[1]) == 3


@pytest.mark.parametrize(
    ("shape", "paragraph"),
    [(_BEVEL, ""), ("", _TABS)],
    ids=["bevel", "tab stop"],
)
async def test_a_shape_openpyxl_cannot_read_does_not_cost_the_charts(
    call: ToolCall, book: Path, shape: str, paragraph: str
) -> None:
    anchor = _SHAPE.format(shape=shape, paragraph=paragraph).encode()
    drawing = _drawing(read_parts(book), "Data")
    _change_part(book, drawing, lambda xml: xml.replace(b"</xdr:wsDr>", anchor))

    await _assert_an_edit_keeps_the_charts(call, book)


_BLIP = rb"(<a:blip [^>]*)/>"


@pytest.mark.parametrize(
    ("tag", "with_effect"),
    [
        (rb"(</(?:xdr:)?spPr></(?:xdr:)?pic>)", rb'<a:sp3d z="9525"><a:bevelT/></a:sp3d>\1'),
        (_BLIP, rb'\1><a:hsl sat="50000"/></a:blip>'),
        (_BLIP, rb"\1><a:blur/></a:blip>"),
        (_BLIP, rb"\1><a:alphaModFix/></a:blip>"),
    ],
    ids=["3-D", "saturation", "blur", "opacity"],
)
async def test_a_picture_with_an_effect_does_not_cost_the_charts(
    call: ToolCall, files: Path, book: Path, tag: bytes, with_effect: bytes
) -> None:
    Image.new("RGB", (8, 8)).save(files / "logo.png")
    await call("insert_image", **BOOK, sheet="Data", image_path="logo.png", at="A20")
    drawing = _drawing(read_parts(book), "Data")
    _change_part(book, drawing, lambda xml: re.sub(tag, with_effect, xml))

    await _assert_an_edit_keeps_the_charts(call, book)


@pytest.mark.parametrize(
    ("place", "effect"),
    [
        ("</c:spPr>", _BEVEL),
        ("<a:defRPr", _TABS),
        ("</a:defRPr>", "<a:effectLst><a:reflection/></a:effectLst>"),
        ("</a:defRPr>", f"<a:effectLst><a:innerShdw>{_COLOR}</a:innerShdw></a:effectLst>"),
        ("</a:defRPr>", f"<a:effectLst><a:outerShdw>{_COLOR}</a:outerShdw></a:effectLst>"),
        ("</a:defRPr>", f"<a:effectLst><a:glow>{_COLOR}</a:glow></a:effectLst>"),
    ],
    ids=["bevel", "tab stop", "reflection", "inner shadow", "outer shadow", "glow"],
)
async def test_a_chart_with_an_effect_openpyxl_cannot_read_is_kept(
    call: ToolCall, book: Path, place: str, effect: str
) -> None:
    chart = _chart_parts(read_parts(book), "Data")[0]
    before, after = place.encode(), (effect + place).encode()
    _change_part(book, chart, lambda xml: xml.replace(before, after, 1))

    await _assert_an_edit_keeps_the_charts(call, book)
