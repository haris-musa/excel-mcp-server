"""Workbooks whose XML writes attributes in single quotes, which XML allows as well.

Excel writes ``name="value"``, other programs write ``name='value'``. An edit has to treat
both the same: the package layer reads parts as text, so each part is put in one form where
it is read from the file.
"""

import re
import shutil
import time
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_mcp import lazy_edit
from excel_mcp.cell_budget import CellBudget
from excel_mcp.xml_quotes import double_quoted
from tests.conftest import ToolCall, lazily
from tests.package_support import assert_package_is_consistent, copy_fixture, read_parts
from tests.test_lazy_edit import STEPS, make_book, snapshot

pytestmark = pytest.mark.anyio

BOOK = {"path": "book.xlsx"}
_TAG = re.compile(r"<[^!?/][^<>]*>")
_DOUBLE_QUOTED = re.compile(r'(\s[\w:.-]+)="([^"\']*)"')
# openpyxl writes the time of the save here.
_REWRITTEN = {"docProps/core.xml"}


def single_quoted(xml: str) -> str:
    """Every attribute that holds no apostrophe written in single quotes."""
    return _TAG.sub(lambda tag: _DOUBLE_QUOTED.sub(r"\1='\2'", tag[0]), xml)


def _requote(path: Path) -> None:
    parts = read_parts(path)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            if name.endswith((".xml", ".vml", ".rels")) and not data.startswith(b"\xff\xfe"):
                data = single_quoted(data.decode("utf-8")).encode("utf-8")
            archive.writestr(name, data)


async def _edited(call: ToolCall, files: Path, fixture: str, sheet: str) -> dict[str, bytes]:
    await call("write_range", path=fixture, sheet=sheet, at="Z1", rows=[[1]])
    await call("insert_rows_or_columns", path=fixture, sheet=sheet, axis="rows", start=1)
    parts = read_parts(files / fixture)
    assert_package_is_consistent(parts)
    load_workbook(files / fixture).close()
    return {name: data for name, data in parts.items() if name not in _REWRITTEN}


@pytest.mark.parametrize(
    ("fixture", "sheet"),
    [
        ("excel_sparklines.xlsx", "Data"),
        ("excel_chartex.xlsx", "Data"),
        ("excel_slicers.xlsx", "Data"),
        ("excel_slicers.xlsx", "Pivot"),
        ("excel_pivot_groups.xlsx", "Data"),
        ("excel_shapes.xlsx", "Data"),
        ("excel_objects.xlsx", "Data"),
        ("excel_controls.xlsx", "Data"),
        ("excel_dynamic_arrays.xlsx", "Data"),
        ("excel_pivot_ext.xlsx", "Report"),
        ("excel_query_table.xlsx", "Stock"),
    ],
)
async def test_single_quoted_workbook_is_edited_like_excel_s_own(
    call: ToolCall, files: Path, fixture: str, sheet: str
) -> None:
    copy_fixture(files, fixture, "double.xlsx")
    _requote(copy_fixture(files, fixture, "single.xlsx"))

    expected = await _edited(call, files, "double.xlsx", sheet)
    found = await _edited(call, files, "single.xlsx", sheet)

    # openpyxl copies a few parts (the theme, PivotTable records) as they are, quotes and all.
    assert found.keys() == expected.keys()
    assert [name for name in expected if double_quoted(found[name]) != expected[name]] == []


def test_double_quoted_rewrites_only_attributes() -> None:
    xml = (
        b"<?xml version='1.0' encoding='UTF-8'?>\n"
        b"<a x='1' y = \"2\" z='say \"hi\"' w=\"it's\"><!-- <b c='3'/> -->"
        b"<t>x='4' &amp; y = \"5\"</t><b c='1 > 0'/></a>"
    )
    assert double_quoted(xml) == (
        b"<?xml version='1.0' encoding='UTF-8'?>\n"
        b'<a x="1" y="2" z="say &quot;hi&quot;" w="it\'s"><!-- <b c=\'3\'/> -->'
        b'<t>x=\'4\' &amp; y = "5"</t><b c="1 > 0"/></a>'
    )


def test_double_quoted_keeps_excel_s_xml_as_it_is() -> None:
    xml = b'<?xml version="1.0"?><a x="1"><t>it\'s = \'x\'</t></a>'
    assert double_quoted(xml) == xml


async def test_a_single_quoted_large_sheet_is_edited_like_excel_s_own(
    call: ToolCall, files: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    make_book(files / "double.xlsx")
    _requote(Path(shutil.copy(files / "double.xlsx", files / "single.xlsx")))

    for tool, arguments in STEPS:
        with lazily(monkeypatch):
            await call(tool, path="single.xlsx", **arguments)
        await call(tool, path="double.xlsx", **arguments)
        assert snapshot(files / "single.xlsx") == snapshot(files / "double.xlsx"), tool
    assert_package_is_consistent(read_parts(files / "single.xlsx"))


def test_a_single_quoted_array_formula_loads_the_sheet_whole(
    files: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    workbook = Workbook()
    for row in range(1, 11):
        workbook.worksheets[0].append([row, f"=A{row}*2"])
    workbook.save(files / "book.xlsx")
    parts = read_parts(files / "book.xlsx")
    sheet = parts["xl/worksheets/sheet1.xml"]
    parts["xl/worksheets/sheet1.xml"] = sheet.replace(b'<c r="B2"', b"<c t='array' r=\"B2\"", 1)
    with zipfile.ZipFile(files / "book.xlsx", "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    with lazily(monkeypatch):
        _, edit = lazy_edit.load(files / "book.xlsx", CellBudget(3_000_000))

    assert edit is None


@pytest.mark.parametrize(
    "xml",
    [
        b"<t>" + b"a= b =" * 400_000 + b"</t>",
        b"<!-- =' " * 400_000,
        b"<![CDATA[ =' " * 400_000 + b"<a b='1'/>",
        b"<a b='1'/>" + b"<!--" * 400_000,
        b"<" * 400_000 + b" a='1'",
        b"<a b='1'" + b" " * 400_000 + b">",
        b"<a " + b"b= " * 400_000,
    ],
    ids=["text", "comments", "cdata", "unclosed", "openings", "spaces", "attributes"],
)
def test_double_quoted_takes_time_in_proportion_to_the_part(xml: bytes) -> None:
    started = time.process_time()
    double_quoted(xml)
    assert time.process_time() - started < 5  # a second or less; quadratic takes many minutes


def test_double_quoted_finds_an_attribute_after_text_that_looks_like_one() -> None:
    xml = b"<a><t>x = 'y' = z</t><b c='1'/><t>= '</t></a>"
    assert double_quoted(xml) == b"<a><t>x = 'y' = z</t><b c=\"1\"/><t>= '</t></a>"
