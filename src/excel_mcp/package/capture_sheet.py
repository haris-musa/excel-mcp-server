"""Reading from the original file what openpyxl is going to drop from a worksheet."""

import re
from html import unescape
from xml.etree import ElementTree

from openpyxl.cell.cell import Cell
from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.errors import WorkbookError
from excel_mcp.lazy_workbook import LazyCells
from excel_mcp.package.model import CellMark, SheetPackage, canonical_sqref
from excel_mcp.package.notes import capture as capture_notes
from excel_mcp.package.opc import REL_BASE, Rel
from excel_mcp.package.pivots import FIELD_KINDS
from excel_mcp.package.pivots import fields as _fields_in
from excel_mcp.package.reader import Reader
from excel_mcp.package.scan import (
    attributes,
    relationship_ids,
    scan,
    scan_fragment,
    with_namespaces,
)
from excel_mcp.package.shape_names import anchored_name, set_name
from excel_mcp.refs import CellRange, parse_range

MARKUP_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_DRAWINGML = "http://schemas.openxmlformats.org/drawingml/2006/main"
_CHART_DATA = "http://schemas.openxmlformats.org/drawingml/2006/chart"

# Elements openpyxl never writes. Ones it models are left to it, even when it omits them
# on purpose (a tool removed the sheet protection, say).
SHEET_ELEMENTS = frozenset(
    [
        "sheetCalcPr",
        "protectedRanges",
        "sortState",
        "dataConsolidate",
        "customSheetViews",
        "phoneticPr",
        "customProperties",
        "cellWatches",
        "ignoredErrors",
        "smartTags",
        "legacyDrawingHF",
        "drawingHF",
        "picture",
        "oleObjects",
        "controls",
        "webPublishItems",
    ]
)
# Relationships openpyxl reads and writes again itself (or deliberately drops).
_SHEET_RELS = {
    REL_BASE + name
    for name in ["hyperlink", "drawing", "comments", "table", "pivotTable", "printerSettings"]
}
_MARKED_CELL = re.compile(rb'<c\s[^>]*?\s(?:cm|vm)="[^"]*"[^>]*?(/?)>')
_VALUE = re.compile(r"<v>(.*?)</v>", re.S)
_EXTENSION_LIST = re.compile(r"<extLst>.*</extLst>", re.S)


def capture_sheet(reader: Reader, name: str, sheet: Worksheet) -> SheetPackage:
    """What openpyxl drops of a sheet."""
    cells = sheet._cells
    data = cells.source.data if isinstance(cells, LazyCells) else reader.xml(name)
    document = scan(data, "sheetData")
    package = SheetPackage(namespaces=document.namespaces)
    legacy = ""
    for child in document.children:
        raw = document.raw(child)
        if child.local == "extLst":
            package.extensions = entries(raw, document.namespaces)
        elif child.local == "conditionalFormatting":
            package.rule_extensions.update(_rule_extensions(raw, document.namespaces))
        elif child.local == "legacyDrawing":
            legacy = raw
        elif child.local in SHEET_ELEMENTS or child.uri == MARKUP_NS:
            local = "controls" if child.uri == MARKUP_NS else child.local
            package.elements.append((local, with_namespaces(raw, document.namespaces)))
    referenced = set().union(
        *(relationship_ids(xml, document.namespaces) for _, xml in package.elements),
        *(relationship_ids(xml, document.namespaces) for xml in package.extensions.values()),
    )
    comments = relationship_ids(legacy, document.namespaces)
    if not _is_drawing(sheet.legacy_drawing or ""):  # openpyxl writes this one back itself
        sheet.legacy_drawing = None
    package.links = reader.links(name, lambda rel: _keeps(rel, referenced, comments))
    if b' cm="' in data or b' vm="' in data:
        package.marks = _marks(data, sheet)
    parts = {rel.type: rel.target for rel in reader.rels(name)}
    for rel in reader.rels(name):
        if rel.id in comments:
            if _is_drawing(rel.target) and rel.target in reader.names:
                capture_notes(reader, sheet, parts.get(REL_BASE + "comments"), rel.target, package)
        elif rel.type == REL_BASE + "drawing" and rel.target in reader.names:
            _drawing(reader, rel.target, package, sheet)
        elif rel.type == REL_BASE + "pivotTable" and rel.target in reader.names:
            _pivot(reader.xml(rel.target), package)
        elif rel.type == REL_BASE + "table" and rel.target in reader.names:
            _table(reader, rel.target, package)
    return package


def _is_drawing(part: str) -> bool:
    """Whether a part is named as a legacy drawing. Uploads are checked by that name, and saving
    declares the part as a drawing, so one that was not checked as such must not be kept."""
    return part.casefold().endswith(".vml")


def _keeps(rel: Rel, referenced: set[str], comments: set[str]) -> bool:
    if rel.id in referenced:
        return True
    return rel.id not in comments and rel.type not in _SHEET_RELS


def _rule_extensions(block: str, namespaces: dict[str, str]) -> dict[tuple[str, str], str]:
    """The ``<extLst>`` of each rule of a conditional format by (range, priority)."""
    sqref = canonical_sqref(attributes(block[: block.index(">") + 1]).get("sqref", ""))
    found = {}
    rules = scan_fragment(block, namespaces)
    for rule in rules.children:
        text = rules.raw(rule)
        priority = attributes(text[: text.index(">") + 1]).get("priority", "")
        if extension := part_extension(with_namespaces(text, namespaces).encode()):
            found[(sqref, priority)] = extension
    return found


def _marks(data: bytes | bytearray, sheet: Worksheet) -> list[CellMark]:
    marks = []
    for found in _MARKED_CELL.finditer(data):
        values = attributes(found.group(0).decode("utf-8"))
        cell = sheet._cells.get(coordinate_to_tuple(values["r"]))
        if not isinstance(cell, Cell):
            continue
        mark = CellMark(
            cell, values.get("cm"), values.get("vm"), value=(cell.value, cell.data_type)
        )
        if mark.cm and not found.group(1):
            body = data[found.end() : data.index(b"</c>", found.end())].decode("utf-8")
            result = _VALUE.search(body)
            if "<f" in body and result:
                mark.cached = (values.get("t", "n"), unescape(result[1]))
        if mark.cm and isinstance(cell.value, ArrayFormula):
            mark.spill = _spilled(sheet, cell, parse_range(cell.value.ref))
        marks.append(mark)
    return marks


def _spilled(sheet: Worksheet, anchor: Cell, area: CellRange) -> list[tuple[Cell, object]]:
    """The cells of an array formula's range that hold the values it spilled."""
    spilled = []
    for row in range(area.min_row, area.max_row + 1):
        for col in range(area.min_col, area.max_col + 1):
            cell = sheet._cells.get((row, col))
            if isinstance(cell, Cell) and cell is not anchor and cell.value is not None:
                spilled.append((cell, (cell.value, cell.data_type)))
    return spilled


def _drawing(reader: Reader, name: str, package: SheetPackage, sheet: Worksheet) -> None:
    document = scan(reader.xml(name))
    package.drawing_namespaces = document.namespaces
    needed: set[str] = set()
    charts: dict[str, list[tuple[int, str | None]]] = {}
    for position, child in enumerate(document.children):
        raw = document.raw(child)
        if _is_chart(raw, document.namespaces):
            charts.setdefault(child.local, []).append((position, anchored_name(raw)))
        else:
            package.place(raw, position)
            needed |= relationship_ids(raw, document.namespaces)
    sheet._images = []  # pyright: ignore[reportAttributeAccessIssue]  # kept as anchors instead
    package.drawing_links = reader.links(name, lambda rel: rel.id in needed)
    # openpyxl reads charts grouped by anchor type, regardless of drawing order.
    kinds = ("absoluteAnchor", "oneCellAnchor", "twoCellAnchor")
    ordered = [item for kind in kinds for item in charts.get(kind, [])]
    loaded = sheet._charts  # pyright: ignore[reportAttributeAccessIssue]
    if len(ordered) != len(loaded):
        raise WorkbookError(f"Cannot match all charts to their drawing on sheet {sheet.title!r}.")
    for chart, (position, title) in zip(loaded, ordered, strict=True):
        package.place(chart, position)
        if title:
            set_name(chart, title)


def _is_chart(anchor: str, namespaces: dict[str, str]) -> bool:
    """Whether an anchor holds a chart openpyxl models, the one kind of shape it is left to."""
    declared = " ".join(f'xmlns{":" + p if p else ""}="{u}"' for p, u in namespaces.items())
    element = ElementTree.fromstring(f"<w {declared}>{anchor}</w>")[0]
    data = element.find(f"{{{_XDR}}}graphicFrame//{{{_DRAWINGML}}}graphicData")
    return data is not None and data.get("uri") == _CHART_DATA


def _pivot(data: bytes, package: SheetPackage) -> None:
    document = scan(data)
    name = attributes(data[document.root_tag[0] : document.root_tag[1]].decode("utf-8"))["name"]
    if extension := part_extension(data):
        package.pivot_extensions[name] = extension
    for kind in FIELD_KINDS:
        for position, field in enumerate(_fields_in(data.decode("utf-8"), kind)):
            if extension := _EXTENSION_LIST.search(field):
                text = with_namespaces(extension[0], document.namespaces)
                package.pivot_fields[name, kind, position] = text


def _table(reader: Reader, name: str, package: SheetPackage) -> None:
    links = reader.links(name, lambda _: True)
    if not links:
        return
    data = reader.xml(name)
    document = scan(data)
    attrs = attributes(data[document.root_tag[0] : document.root_tag[1]].decode("utf-8"))
    table_name = attrs.get("name") or attrs.get("displayName", "")
    if table_name:
        package.table_links[table_name] = links


def entries(extension_list: str, namespaces: dict[str, str]) -> dict[str, str]:
    """The entries of an ``<extLst>`` by uri."""
    document = scan_fragment(extension_list, namespaces)
    found = {}
    for entry in document.children:
        raw = document.raw(entry)
        found[attributes(raw[: raw.index(">") + 1]).get("uri", "")] = with_namespaces(
            raw, namespaces
        )
    return found


def part_extension(data: bytes) -> str | None:
    """The ``<extLst>`` that closes a part, which openpyxl writes without its content."""
    document = scan(data)
    for child in document.children:
        if child.local == "extLst":
            return with_namespaces(document.raw(child), document.namespaces)
    return None
