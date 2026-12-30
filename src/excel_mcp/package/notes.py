"""Notes as Excel saved them. A copy carries the same rich text, box and pictures."""

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.lazy_workbook import held_cells
from excel_mcp.package import note_xml, vml
from excel_mcp.package.model import Link, SheetPackage
from excel_mcp.package.note_grid import Grid
from excel_mcp.package.note_xml import Box, Place
from excel_mcp.package.opc import REL_BASE, rels_name
from excel_mcp.package.patch import Edit, splice
from excel_mcp.package.reader import Reader
from excel_mcp.package.scan import relationship_ids, remap_relationship_ids, with_namespaces
from excel_mcp.refs import cell_name

if TYPE_CHECKING:
    from excel_mcp.package.restore import Restorer

_NUMBER = re.compile(rb"_x0000_s\d+")
_WRITTEN_TEXT = re.compile(
    r'(<comment\b[^>]*\bref="([A-Z]+\d+)"[^>]*>)<text(?:\s*/>|\b.*?</text>)', re.S
)


@dataclass(frozen=True, slots=True)
class Look:
    text: str
    xml: bytes
    box: Box
    size: tuple[int, int]
    shape_type: str
    links: list[Link]
    namespaces: dict[str, str]


class KeptNote(Comment):
    def __init__(self, note: Comment, look: Look) -> None:
        super().__init__(note.text, note.author, note.height, note.width)
        self.look = look
        self.xml = look.xml

    def __copy__(self) -> "KeptNote":
        return KeptNote(self, self.look)


def capture(
    reader: Reader,
    sheet: Worksheet,
    comments: str | None,
    drawing: str,
    package: SheetPackage,
) -> None:
    """Keep each shape with its own links, and each shape type only once."""
    data = reader.xml(drawing)
    document = note_xml.drawing(data)
    scope = document.namespaces
    # Give openpyxl a fresh drawing even in .xlsm. Otherwise it reuses old part names
    # and retains note shapes whose type differs from its own.
    package.original_vml = sheet.legacy_drawing
    sheet.legacy_drawing = None
    package.vml = vml.preserved_shapes(document)
    package.vml_namespaces = scope
    reader.charge(sum(len(xml.encode()) for xml in package.vml))
    needed = {i for xml in package.vml for i in relationship_ids(xml, scope)}
    pictures: dict[Place, set[str]] = {}
    if rels_name(drawing) in reader.names:
        for box in document.boxes:
            ids = relationship_ids(data[box.start : box.end].decode(), scope)
            if ids:
                pictures[box.place] = ids
    used = needed.union(*pictures.values())
    links = {link.id: link for link in reader.links(drawing, lambda rel: rel.id in used)}
    package.vml_links = [link for i, link in links.items() if i in needed]
    if comments is None or comments not in reader.names:
        return
    texts = note_xml.texts(reader.xml(comments))
    cells = held_cells(sheet)
    types: dict[str, str] = {}
    grid = Grid(sheet)
    for box in document.boxes:
        cell = cells.get(box.place)
        if (
            cell is None
            or cell.comment is None
            or (text := texts.get(cell_name(*box.place))) is None
        ):
            continue
        if box.type not in types and box.type in document.types:
            types[box.type] = with_namespaces(document.types[box.type], scope)
            reader.charge(len(types[box.type].encode()))
        xml = data[box.start : box.end]
        reader.charge(len(xml) + len(text.encode()))
        look = Look(
            text,
            xml,
            box,
            grid.size(box.anchor) if box.anchor else (0, 0),
            types.get(box.type, ""),
            [links[i] for i in sorted(pictures.get(box.place, ())) if i in links],
            scope,
        )
        cell.comment = KeptNote(cell.comment, look)


def kept(sheet: Worksheet) -> dict[Place, KeptNote]:
    return {
        place: cell.comment
        for place, cell in held_cells(sheet).items()
        if isinstance(cell.comment, KeptNote)
    }


def prepare(workbook: Workbook) -> None:
    """Move notes while lazy sheets still have all their row dimensions."""
    for sheet in workbook.worksheets:
        notes = kept(sheet)
        if not notes:
            continue
        grid = Grid(sheet)
        for place, note in notes.items():
            note.xml = _moved(note.look, place, grid)


def _moved(look: Look, place: Place, grid: Grid) -> bytes:
    box = look.box
    edits: list[Edit] = []
    if box.place != place:
        edits.append((*box.spans["Row"], str(place[0] - 1).encode()))
        edits.append((*box.spans["Column"], str(place[1] - 1).encode()))
    if box.anchor and (edits or grid.size(box.anchor) != look.size):
        anchor = grid.moved(box.anchor, look.size, box.place, place)
        edits.append((*box.spans["Anchor"], anchor))
    return splice(look.xml, edits) if edits else look.xml


def restore(restorer: "Restorer", sheet: Worksheet, sheet_part: str) -> None:
    """Put rich text and boxes back, using the ids assigned after merging controls."""
    notes = kept(sheet)
    if not notes:
        return
    files = restorer.package
    parts = {rel.type: rel.target for rel in files.rels(sheet_part)}
    comments, drawing = parts[REL_BASE + "comments"], parts[REL_BASE + "vmlDrawing"]
    texts = {cell_name(*place): note.look.text for place, note in notes.items()}
    written = files.read(comments).decode()
    written = _WRITTEN_TEXT.sub(lambda m: m[1] + texts[m[2]] if m[2] in texts else m[0], written)
    files.write(comments, written.encode())

    data = files.read(drawing)
    document = note_xml.drawing(data)
    attach = restorer.linker(drawing)
    types: dict[str, str] = {}
    edits: list[Edit] = []
    for box in document.boxes:
        note = notes.get(box.place)
        if note is None:
            continue
        look = note.look
        xml = note.xml
        if look.box.id != box.id:
            end = xml.index(b">")
            xml = _NUMBER.sub(box.id.encode(), xml[:end]) + xml[end:]
        if look.namespaces != document.namespaces:
            xml = with_namespaces(xml.decode(), look.namespaces).encode()
        if look.links:
            mapping = {link.id: attach(link) for link in look.links}
            xml = remap_relationship_ids(xml.decode(), mapping, look.namespaces).encode()
        edits.append((box.start, box.end, xml))
        if look.shape_type and look.box.type not in document.types:
            types[look.box.type] = look.shape_type
    edits.append((document.close, document.close, "".join(types.values()).encode()))
    files.write(drawing, splice(data, edits))
