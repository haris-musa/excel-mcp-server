"""What an edit through the server keeps of content openpyxl cannot model.

The fixtures were saved by Microsoft Excel; see tests/fixtures/README.md.
"""

import re
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table

from tests.conftest import ToolCall
from tests.package_builders import (
    declare_r_on_sheets,
    threaded_sheets_workbook,
    threaded_workbook,
    value_metadata_workbook,
)
from tests.package_support import (
    assert_package_is_consistent,
    content_type,
    copy_fixture,
    read_parts,
    relationships,
    sheet_ids,
    sheet_part,
    text,
    write_parts,
)

pytestmark = pytest.mark.anyio

BOOK = {"path": "book.xlsx"}
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"


async def _edit_and_read(call: ToolCall, files: Path, fixture: str, sheet: str) -> dict[str, bytes]:
    copy_fixture(files, fixture)
    await call("write_range", **BOOK, sheet=sheet, at="Z1", rows=[[1]])
    parts = read_parts(files / "book.xlsx")
    assert_package_is_consistent(parts)
    load_workbook(files / "book.xlsx").close()
    return parts


async def test_sparklines_and_extended_rules_survive_edits(call: ToolCall, files: Path) -> None:
    copy_fixture(files, "excel_sparklines.xlsx")
    original = text(read_parts(files / "book.xlsx"), "xl/worksheets/sheet2.xml")

    await call("write_range", **BOOK, sheet="Data", at="Z1", rows=[[1]])
    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=3)
    parts = read_parts(files / "book.xlsx")
    sheet = text(parts, sheet_part(parts, "Data"))

    assert sheet.count("<x14:sparklineGroup ") == 3
    assert sheet.count("<x14:sparkline>") == 21  # each group grows over the inserted row
    assert sheet.count("<x14:cfRule ") == 2
    assert "<xm:f>Lists!$A$1:$A$3</xm:f>" in sheet
    assert sheet.count("<conditionalFormatting ") == 3
    assert len(re.findall(r"<ext [^>]*uri=", sheet)) == len(re.findall(r"<ext [^>]*uri=", original))
    assert_package_is_consistent(parts)


async def test_data_bar_stays_linked_to_its_extended_rule(call: ToolCall, files: Path) -> None:
    parts = await _edit_and_read(call, files, "excel_sparklines.xlsx", "Data")
    sheet = text(parts, sheet_part(parts, "Data"))

    linked = re.findall(r"<x14:id>(\{[^}]*\})</x14:id>", sheet)
    assert len(linked) == 1
    assert f'<x14:cfRule type="dataBar" id="{linked[0]}"' in sheet


async def test_new_chart_types_and_shapes_survive(call: ToolCall, files: Path) -> None:
    parts = await _edit_and_read(call, files, "excel_chartex.xlsx", "Data")
    drawing = text(parts, "xl/drawings/drawing1.xml")
    sheet_rels = relationships(parts, sheet_part(parts, "Data"))
    drawing_rels = relationships(parts, "xl/drawings/drawing1.xml")

    assert any(kind == "drawing" for kind, _ in sheet_rels.values())
    assert (
        drawing.count('graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"')
        == 4
    )
    assert sum(1 for kind, _ in drawing_rels.values() if kind == "chartEx") == 4
    for _, target in drawing_rels.values():
        assert target in parts
    for number in range(1, 5):
        chart = relationships(parts, f"xl/charts/chartEx{number}.xml")
        assert {kind for kind, _ in chart.values()} == {"chartStyle", "chartColorStyle"}
    assert "A note" in drawing and 'name="Rect"' in drawing
    assert drawing.count("<c:chart ") == 1  # the column chart openpyxl rewrote
    ids = re.findall(r"<(?:xdr:)?cNvPr id=\"(\d+)\"", drawing)
    assert len(ids) == len(set(ids) - {"0"}) + ids.count("0")
    assert text(parts, "xl/workbook.xml").count('name="_xlchart.v1.') >= 6


async def test_shapes_keep_their_links_to_places_in_the_workbook(
    call: ToolCall, files: Path
) -> None:
    """Excel does not open a drawing with a link whose relationship is missing."""
    base = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    drawing, rels = "xl/drawings/drawing1.xml", "xl/drawings/_rels/drawing1.xml.rels"
    path = copy_fixture(files, "excel_shapes.xlsx")
    parts = read_parts(path)
    link = f'name="Box"><a:hlinkClick xmlns:r="{base}" r:id="rId7"/>'
    saved = f'Type="{base}/hyperlink" Target="#Data!B2"/>'
    parts[drawing] = parts[drawing].replace(b'name="Box">', link.encode())
    parts[rels] = parts[rels].replace(
        b"</Relationships>", f'<Relationship Id="rId7" {saved}</Relationships>'.encode()
    )
    write_parts(path, parts)

    await call("write_range", **BOOK, sheet="Data", at="Z1", rows=[[1]])
    await call("copy_sheet", **BOOK, sheet="Data", new_name="Copy")
    parts = read_parts(path)

    for number in (1, 2):
        found = re.search(
            r'name="Box"><a:hlinkClick [^>]*r:id="(\w+)"',
            text(parts, f"xl/drawings/drawing{number}.xml"),
        )
        assert found
        relations = text(parts, f"xl/drawings/_rels/drawing{number}.xml.rels")
        assert f'<Relationship Id="{found[1]}" {saved}' in relations


async def test_slicers_and_timelines_follow_the_sheet_numbers(call: ToolCall, files: Path) -> None:
    copy_fixture(files, "excel_slicers.xlsx")
    await call("create_sheet", **BOOK, new_name="First", position=1)
    parts = read_parts(files / "book.xlsx")
    ids = sheet_ids(parts)

    assert ids == {"First": 1, "Pivot": 2, "Data": 3}
    caches = {n: text(parts, n) for n in parts if "slicerCaches/" in n or "timelineCaches/" in n}
    assert len(caches) == 4
    pivot_users = [xml for xml in caches.values() if "<pivotTables>" in xml]
    assert len(pivot_users) == 3
    for xml in pivot_users:
        assert re.search(rf'<pivotTable tabId="{ids["Pivot"]}" name="PivotSales"/>', xml)
    table_cache = next(xml for xml in caches.values() if "tableSlicerCache" in xml)
    assert 'tableId="1"' in table_cache
    assert_package_is_consistent(parts)


async def test_slicer_parts_stay_reachable_from_their_owners(call: ToolCall, files: Path) -> None:
    parts = await _edit_and_read(call, files, "excel_slicers.xlsx", "Data")
    workbook = text(parts, "xl/workbook.xml")

    kinds = {"slicerCache", "timelineCache"}
    reachable = {t for k, t in relationships(parts, "xl/workbook.xml").values() if k in kinds}
    assert len(reachable) == 4
    for rel_id in re.findall(r'<x1[45]:(?:slicerCache|timelineCacheRef) r:id="(rId\d+)"', workbook):
        assert relationships(parts, "xl/workbook.xml")[rel_id][1] in reachable
    for sheet in ("Pivot", "Data"):
        part = sheet_part(parts, sheet)
        kinds = {kind for kind, _ in relationships(parts, part).values()}
        assert "slicer" in kinds
        assert text(parts, part).count("slicerList") >= 2
    for name in ("Slicer_Product", "Slicer_Region", "Slicer_Region1", "NativeTimeline_Date"):
        assert f'definedName name="{name}"' in workbook
    pivot = text(parts, "xl/pivotCache/pivotCacheDefinition1.xml")
    assert 'pivotCacheDefinition pivotCacheId="' in pivot  # what slicer caches find the cache by
    assert "<x14:pivotTableDefinition" in text(parts, "xl/pivotTables/pivotTable1.xml")


async def test_form_controls_and_notes_share_the_vml_drawing(call: ToolCall, files: Path) -> None:
    parts = await _edit_and_read(call, files, "excel_controls.xlsx", "Data")
    part = sheet_part(parts, "Data")
    sheet = text(parts, part)
    vml_names = [t for k, t in relationships(parts, part).values() if k == "vmlDrawing"]

    assert len(vml_names) == 1
    vml = text(parts, vml_names[0])
    assert 'ObjectType="Checkbox"' in vml and 'ObjectType="Drop"' in vml
    assert 'ObjectType="Note"' in vml
    shape_ids = re.findall(r'(?:id|o:spid)="(_x0000_s\d+)"', vml)
    assert sorted(shape_ids) == ["_x0000_s1025", "_x0000_s1026", "_x0000_s1027"]
    controls = re.findall(r'<control shapeId="(\d+)"', sheet)
    assert controls == ["1025", "1026"]
    assert all(f"_x0000_s{number}" in vml for number in controls)
    assert sum(1 for k, _ in relationships(parts, part).values() if k == "ctrlProp") == 2
    assert "<legacyDrawing " in sheet and "<controls>" in sheet


async def test_controls_of_a_macro_enabled_workbook_keep_their_types(
    call: ToolCall, files: Path
) -> None:
    """Excel does not open a workbook that declares no type for the parts of its controls."""
    path = copy_fixture(files, "excel_controls.xlsm", "book.xlsm")
    before = read_parts(path)
    parts = [name for name in before if re.match(r"xl/(activeX|ctrlProps)/[^/]*$", name)]
    assert len(parts) == 3

    await call("write_range", path="book.xlsm", sheet="Sheet1", at="A1", rows=[["y"]])

    after = read_parts(path)
    for name in parts:
        assert after[name] == before[name]
        assert content_type(after, name) == content_type(before, name)
    assert_package_is_consistent(after)


async def test_threaded_comments_survive_when_sheets_declare_r(call: ToolCall, files: Path) -> None:
    """A workbook saved by openpyxl with lxml installed declares ``r`` on each ``<sheet>``."""
    threaded_workbook(files / "source.xlsx")
    declare_r_on_sheets(files / "source.xlsx", files / "book.xlsx")
    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=1, count=2)
    parts = read_parts(files / "book.xlsx")
    threads = text(parts, "xl/threadedComments/threadedComment1.xml")

    assert re.findall(r'<threadedComment ref="([A-Z]+\d+)"', threads) == ["B4", "B4", "C5"]
    assert_package_is_consistent(parts)


async def test_threaded_comments_follow_their_notes(call: ToolCall, files: Path) -> None:
    threaded_workbook(files / "book.xlsx")
    await call("insert_rows_or_columns", **BOOK, sheet="Data", axis="rows", start=1, count=2)
    parts = read_parts(files / "book.xlsx")
    threads = text(parts, "xl/threadedComments/threadedComment1.xml")

    assert re.findall(r'<threadedComment ref="([A-Z]+\d+)"', threads) == ["B4", "B4", "C5"]
    assert "xl/persons/person.xml" in parts
    kinds = {k for k, _ in relationships(parts, sheet_part(parts, "Data")).values()}
    assert "threadedComment" in kinds
    assert_package_is_consistent(parts)

    await call("delete_note", **BOOK, sheet="Data", cell="B4")
    threads = text(read_parts(files / "book.xlsx"), "xl/threadedComments/threadedComment1.xml")
    assert re.findall(r'<threadedComment ref="([A-Z]+\d+)"', threads) == ["C5"]

    await call("delete_note", **BOOK, sheet="Data", cell="C5")
    parts = read_parts(files / "book.xlsx")
    assert not [n for n in parts if "threadedComments/" in n]
    assert "xl/persons/person.xml" in parts


async def test_threaded_comments_of_each_sheet_stay_with_it(call: ToolCall, files: Path) -> None:
    threaded_sheets_workbook(files / "book.xlsx")
    for cell in ("H30", "H31"):
        await call("write_range", **BOOK, sheet="One", at=cell, rows=[["x"]])
        parts = read_parts(files / "book.xlsx")
        for sheet, thread in (("One", "First"), ("Two", "Second")):
            targets = [
                t
                for k, t in relationships(parts, sheet_part(parts, sheet)).values()
                if k == "threadedComment"
            ]
            assert len(targets) == 1
            assert f"<text>{thread}</text>" in text(parts, targets[0])
        assert_package_is_consistent(parts)


async def test_cell_metadata_follows_the_values_it_describes(call: ToolCall, files: Path) -> None:
    value_metadata_workbook(files / "book.xlsx")
    await call("write_range", **BOOK, sheet="Sheet", at="B1", rows=[["changed"]])
    parts = read_parts(files / "book.xlsx")
    sheet = text(parts, sheet_part(parts, "Sheet"))

    assert re.search(r'<c r="A1"[^>]* vm="1"', sheet)
    assert not re.search(r'<c r="B1"[^>]* vm=', sheet)
    assert "<valueMetadata" in text(parts, "xl/metadata.xml")
    assert_package_is_consistent(parts)


@pytest.mark.parametrize(
    "fixture",
    ["excel_sparklines.xlsx", "excel_chartex.xlsx", "excel_slicers.xlsx", "excel_controls.xlsx"],
)
async def test_editing_again_changes_nothing_that_was_preserved(
    call: ToolCall, files: Path, fixture: str
) -> None:
    copy_fixture(files, fixture)
    sheet = "Pivot" if "slicers" in fixture else "Data"
    await call("write_range", **BOOK, sheet=sheet, at="Z1", rows=[[1]])
    first = read_parts(files / "book.xlsx")
    await call("write_range", **BOOK, sheet=sheet, at="Z2", rows=[[2]])
    await call("write_range", **BOOK, sheet=sheet, at="Z3", rows=[[3]])
    third = read_parts(files / "book.xlsx")

    assert sorted(first) == sorted(third)
    for name, data in first.items():
        if "worksheets/sheet" in name and not name.endswith(".rels"):
            tail = lambda xml: xml.decode()[xml.decode().rindex("</sheetData>") :]  # noqa: E731
            assert tail(data) == tail(third[name]), name
        elif not name.startswith("xl/worksheets/") and name not in (
            "docProps/core.xml",
            "xl/charts/chart1.xml",
        ):
            assert data == third[name], name


async def test_a_table_slicer_follows_its_table_when_tables_are_renumbered(
    call: ToolCall, files: Path
) -> None:
    copy_fixture(files, "excel_slicers.xlsx")
    await call("write_range", **BOOK, sheet="Pivot", at="H1", rows=[["a", "b"], [1, 2]])
    await call("set_table", **BOOK, sheet="Pivot", range="H1:I2", name="Extra")
    parts = read_parts(files / "book.xlsx")

    ids = {}
    for name in parts:
        if name.startswith("xl/tables/"):
            table = text(parts, name)
            ids[re.search(r'\bname="(\w+)"', table)[1]] = re.search(r'\bid="(\d+)"', table)[1]  # type: ignore[index]
    caches = [text(parts, n) for n in parts if "slicerCaches/" in n]
    table_slicer = next(xml for xml in caches if "tableSlicerCache" in xml)

    assert ids == {"Extra": "1", "Sales": "2"}
    assert f'tableId="{ids["Sales"]}"' in table_slicer


async def test_query_table_part_and_table_rels_survive_edits(call: ToolCall, files: Path) -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Query"
    ws.append(["ColA", "ColB"])
    ws.append([1, 2])
    ws.add_table(Table(displayName="qBig", ref="A1:B2"))
    book_path = files / "book.xlsx"
    wb.save(book_path)

    entries = read_parts(book_path)

    entries["xl/tables/table1.xml"] = entries["xl/tables/table1.xml"].replace(
        b'displayName="qBig"', b'displayName="qBig" tableType="queryTable"'
    )
    entries["xl/tables/_rels/table1.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" '
        b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" '
        b'Target="../queryTables/queryTable1.xml"/>'
        b"</Relationships>"
    )
    entries["xl/queryTables/queryTable1.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        b'name="qBig" connectionId="1"/>'
    )
    entries["[Content_Types].xml"] = entries["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/xl/queryTables/queryTable1.xml" '
        b'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/>'
        b"</Types>",
    )
    write_parts(book_path, entries)

    await call("write_range", **BOOK, sheet="Query", at="D1", rows=[["x"]])
    parts = read_parts(book_path)

    assert "xl/queryTables/queryTable1.xml" in parts
    assert "xl/tables/_rels/table1.xml.rels" in parts
    assert any(
        kind == "queryTable" and target == "xl/queryTables/queryTable1.xml"
        for kind, target in relationships(parts, "xl/tables/table1.xml").values()
    )
    assert_package_is_consistent(parts)


async def test_paired_pivottable_tag_blocks_pivot_deletion(
    call: ToolCall, call_error: ToolCall, files: Path
) -> None:
    copy_fixture(files, "excel_slicers.xlsx")
    book_path = files / "book.xlsx"
    parts = read_parts(book_path)
    cache_part = "xl/slicerCaches/slicerCache1.xml"
    original = parts[cache_part].decode("utf-8")
    rewritten = re.sub(
        r"<(pivotTable\b[^>]*?)\s*/>",
        r"<\1></pivotTable>",
        original,
    )
    assert "</pivotTable>" in rewritten
    parts[cache_part] = rewritten.encode("utf-8")
    write_parts(book_path, parts)

    error = await call_error("delete_pivot_table", **BOOK, sheet="Pivot", name="PivotSales")
    assert "Slicer_Product" in error


async def test_single_quoted_slicer_cache_survives_unrelated_edit(
    call: ToolCall, files: Path
) -> None:
    copy_fixture(files, "excel_slicers.xlsx")
    book_path = files / "book.xlsx"
    parts = read_parts(book_path)
    slicer_part = "xl/slicers/slicer1.xml"
    original = parts[slicer_part].decode("utf-8")
    rewritten = original.replace('cache="Slicer_Product"', "cache='Slicer_Product'")
    assert "cache='Slicer_Product'" in rewritten
    parts[slicer_part] = rewritten.encode("utf-8")
    write_parts(book_path, parts)

    await call("write_range", **BOOK, sheet="Data", at="F1", rows=[["note"]])
    after = read_parts(book_path)
    assert "xl/slicerCaches/slicerCache1.xml" in after
    assert 'definedName name="Slicer_Product"' in text(after, "xl/workbook.xml")
    assert_package_is_consistent(after)

    await call("delete_slicer", **BOOK, sheet="Pivot", name="Product")


async def test_copying_a_thread_leaves_it_on_the_source(call: ToolCall, files: Path) -> None:
    path = files / "book.xlsx"
    threaded_workbook(path)
    await call("copy_range", **BOOK, sheet="Data", range="B2", at="D7")
    parts = read_parts(path)
    threads = text(parts, "xl/threadedComments/threadedComment1.xml")
    assert re.findall(r'<threadedComment ref="([A-Z]+\d+)"', threads) == ["B2", "B2", "C3"]
    workbook = load_workbook(path)
    try:
        source = workbook["Data"]["B2"].comment
        copy = workbook["Data"]["D7"].comment
        assert source and copy and source.author.startswith("tc=")
        assert not copy.author.startswith("tc=")
        assert copy.text == source.text
    finally:
        workbook.close()
