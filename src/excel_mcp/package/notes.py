"""Notes as they are in the file.

openpyxl reads the plain text of a note and writes it back in a box of its own: the size, place
and colours of the box, a picture in it, the fonts of the text and whether the note is always
shown are lost. A tool that changes a note makes a new one, so a note that came with the file is
saved with the text and the box it came with, moved as far as its cell was.
"""

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from openpyxl.comments import Comment
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.lazy_workbook import held_cells
from excel_mcp.package.anchors import EMU_PER_PIXEL, Geometry
from excel_mcp.package.model import Link
from excel_mcp.package.opc import REL_BASE
from excel_mcp.package.patch import Edit, splice
from excel_mcp.package.reader import Reader
from excel_mcp.package.scan import (
    attributes,
    relationship_ids,
    scan,
    scan_fragment,
    with_namespaces,
)
from excel_mcp.refs import MAX_COLUMN, MAX_ROW, cell_name

if TYPE_CHECKING:
    from excel_mcp.package.restore import Restorer

_NOTE = re.compile(r'\bObjectType="Note"')
_PLACE = re.compile(r"(<(?:[\w.-]+:)?(Row|Column|Anchor)>)([^<]*)(?=</)")
_TYPE = re.compile(r'\btype="#([^"]*)"')
_ID = re.compile(r'\bid="([^"]*)"')
_NUMBER = re.compile(r"(?<=_x0000_s)\d+")
# More rows or columns than a box covers, to spend no time on an anchor that is made up.
_MOST_LINES = 1000
_WRITTEN_TEXT = re.compile(
    r'(<comment\b[^>]*\bref="([A-Z]+\d+)"[^>]*>)<text(?:\s*/>|\b.*?</text>)', re.S
)


@dataclass(frozen=True)
class Look:
    """The text and the box of a note as XML, with the size of the box in EMU and the shape type
    and links it uses."""

    text: str
    box: str
    size: tuple[int, int]
    shape_type: str
    links: list[Link]


class KeptNote(Comment):
    """A note that came with the file. Copies of it, as made for a sort or a paste, look alike."""

    def __init__(self, note: Comment, look: Look) -> None:
        super().__init__(note.text, note.author, note.height, note.width)
        self.look = look

    def __copy__(self) -> "KeptNote":
        return KeptNote(self, self.look)


def capture(reader: Reader, sheet: Worksheet, comments: str, drawing: str) -> None:
    """Replace the notes openpyxl made of a sheet's comments by ones that keep their look."""
    texts = _texts(reader.xml(comments))
    document = scan(reader.xml(drawing))
    raws = [document.raw(child) for child in document.children]
    geometry = Geometry(sheet)
    boxes = {_cell(raw): raw for raw in raws if _NOTE.search(raw)}
    types = {_id(raw): raw for raw in raws if not _NOTE.search(raw)}
    for (row, column), cell in held_cells(sheet).items():
        box = boxes.get((row, column))
        text = texts.get(cell_name(row, column))
        if cell.comment is None or box is None or text is None:
            continue
        anchor = next((_corners(m) for m in _PLACE.finditer(box) if m[2] == "Anchor"), None)
        used = relationship_ids(box, document.namespaces)
        found = _TYPE.search(box)
        shape_type = types.get(found[1], "") if found else ""
        look = Look(
            text,
            with_namespaces(box, document.namespaces),
            _size(anchor, geometry) if anchor else (0, 0),
            shape_type and with_namespaces(shape_type, document.namespaces),
            reader.links(drawing, lambda rel, used=used: rel.id in used) if used else [],
        )
        cell.comment = KeptNote(cell.comment, look)


def kept(sheet: Worksheet) -> dict[tuple[int, int], Look]:
    """The look of the notes of a sheet that came with the file, by row and column."""
    return {
        place: cell.comment.look
        for place, cell in held_cells(sheet).items()
        if isinstance(cell.comment, KeptNote)
    }


def restore(restorer: "Restorer", sheet: Worksheet, sheet_part: str) -> None:
    """Put the look of the kept notes into the parts openpyxl wrote for the notes of a sheet."""
    looks = kept(sheet)
    if not looks:
        return
    files = restorer.package
    parts = {rel.type: rel.target for rel in files.rels(sheet_part)}
    comments, drawing = parts[REL_BASE + "comments"], parts[REL_BASE + "vmlDrawing"]
    texts = {cell_name(*place): look.text for place, look in looks.items()}
    written = files.read(comments).decode("utf-8")
    written = _WRITTEN_TEXT.sub(lambda m: m[1] + texts[m[2]] if m[2] in texts else m[0], written)
    files.write(comments, written.encode("utf-8"))

    data = files.read(drawing)
    document = scan(data)
    raws = {child: document.raw(child) for child in document.children}
    types = {_id(raw): "" for raw in raws.values()}
    boxes = {_cell(raw): child for child, raw in raws.items() if _NOTE.search(raw)}
    geometry = Geometry(sheet)
    edits: list[Edit] = []
    for child, raw in raws.items():
        look = looks.get(_cell(raw)) if _NOTE.search(raw) else None
        if look is None:
            continue
        if boxes[_cell(raw)] is not child:
            # openpyxl leaves a box of another shape in the VML of a macro-enabled workbook.
            edits.append((child.start, child.end, b""))
            continue
        box = _moved(look, *_cell(raw), geometry)
        if look.links:
            (box,) = restorer.attach(drawing, look.links, [box], {})
        tag = box[: box.index(">")]
        number = _NUMBER.search(raw)
        assert number is not None
        box = _NUMBER.sub(number[0], tag) + box[len(tag) :]
        edits.append((child.start, child.end, box.encode("utf-8")))
        if look.shape_type:
            types.setdefault(_id(look.shape_type), look.shape_type)
    edits.append((document.close_tag, document.close_tag, "".join(types.values()).encode("utf-8")))
    files.write(drawing, splice(data, edits))


def _texts(comments: bytes) -> dict[str, str]:
    """The ``<text>`` of each comment by cell."""
    document = scan(comments)
    texts = {}
    for child in document.children:
        if child.local != "commentList":
            continue
        listed = scan_fragment(document.raw(child), document.namespaces)
        for comment in listed.children:
            raw = listed.raw(comment)
            parts = scan_fragment(raw, document.namespaces)
            for part in parts.children:
                if part.local == "text":
                    ref = attributes(raw[: raw.index(">") + 1])["ref"]
                    scope = {**document.namespaces, **parts.namespaces}
                    texts[ref] = with_namespaces(parts.raw(part), scope)
    return texts


def _id(shape: str) -> str:
    found = _ID.search(shape[: shape.index(">")])
    return found[1] if found else ""


def _cell(box: str) -> tuple[int, int]:
    """The row and column (1-based) of the cell a box belongs to; (0, 0) if it names none."""
    place = {m[2]: int(m[3]) + 1 for m in _PLACE.finditer(box) if m[3].strip().isdecimal()}
    return place.get("Row", 0), place.get("Column", 0)


def _moved(look: Look, row: int, column: int, geometry: Geometry) -> str:
    """The box of a note that is now on this cell. As in Excel, it moves as far as the cell did
    and keeps its size, whatever happened to the rows and columns under it."""
    old_row, old_column = _cell(look.box)

    def move(match: re.Match[str]) -> str:
        if match[2] != "Anchor":
            return f"{match[1]}{(row if match[2] == 'Row' else column) - 1}"
        corners = _corners(match)
        if corners is None:
            return match[0]
        if (row, column) == (old_row, old_column) and _size(corners, geometry) == look.size:
            return match[0]
        left, x, top, y, *_ = corners
        left = max(0, min(left + column - old_column, MAX_COLUMN - 1))
        top = max(0, min(top + row - old_row, MAX_ROW - 1))
        right, x2 = _end(geometry, False, left, x, look.size[0])
        bottom, y2 = _end(geometry, True, top, y, look.size[1])
        return f"{match[1]}{left}, {x}, {top}, {y}, {right}, {x2}, {bottom}, {y2}"

    return _PLACE.sub(move, look.box)


def _corners(anchor: re.Match[str]) -> list[int] | None:
    """The first and the last column and row (0-based) under a box, each with an offset into it;
    None if the anchor is not such a list, which Excel accepts."""
    numbers = [int(number) for number in re.findall(r"-?\d+", anchor[3])]
    return numbers if len(numbers) == 8 else None


def _size(corners: list[int], geometry: Geometry) -> tuple[int, int]:
    """The width and height in EMU of a box with these corners."""
    left, x, top, y, right, x2, bottom, y2 = corners
    return _length(geometry, False, left, x, right, x2), _length(geometry, True, top, y, bottom, y2)


def _length(
    geometry: Geometry, rows: bool, first: int, offset: int, last: int, end_offset: int
) -> int:
    last = min(last, first + _MOST_LINES)
    whole = sum(geometry.size(rows, line + 1) for line in range(first, last))
    # An offset past the end of its line, as of one that is hidden, counts up to that end.
    end = min(end_offset * EMU_PER_PIXEL, geometry.size(rows, last + 1))
    return whole - offset * EMU_PER_PIXEL + end


def _end(geometry: Geometry, rows: bool, line: int, offset: int, size: int) -> tuple[int, int]:
    """The line and the offset into it where a box of this size ends."""
    distance = offset * EMU_PER_PIXEL + size
    last = min(line + _MOST_LINES, (MAX_ROW if rows else MAX_COLUMN) - 1)
    while line < last and distance >= geometry.size(rows, line + 1):
        distance -= geometry.size(rows, line + 1)
        line += 1
    return line, round(distance / EMU_PER_PIXEL)
