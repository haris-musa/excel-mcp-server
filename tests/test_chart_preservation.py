"""What edits keep of the charts Excel saved (tests/fixtures/excel_charts.xlsx)."""

import re
import zipfile
from pathlib import Path

import pytest
from mcp import Client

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
)

pytestmark = pytest.mark.anyio

BOOK = {"path": "book.xlsx"}
_FRAME = re.compile(r'cNvPr\b[^>]*?\bname="([^"]*)".*?<(?:c:)?chart\b[^>]*?:id="([^"]*)"', re.S)
_TEXT_LINK = re.compile(r'textlink="([^"]*)"')
_REFERENCE = re.compile(r"<(c:f|c15:f|c15:sqref)>([^<]*)</")


@pytest.fixture
def book(files: Path) -> Path:
    return copy_fixture(files, "excel_charts.xlsx")


def _chart_parts(parts: dict[str, bytes], sheet: str) -> list[str]:
    """The parts of the charts of a sheet, in the order of its drawing."""
    rels = relationships(parts, sheet_part(parts, sheet)).values()
    drawing = next(target for kind, target in rels if kind == "drawing")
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
    with zipfile.ZipFile(book, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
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
