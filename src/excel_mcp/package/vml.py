"""Merge the form controls Excel saved with the fresh note shapes openpyxl wrote."""

import re
from collections.abc import Iterable
from itertools import count

from excel_mcp.package.note_xml import Drawing
from excel_mcp.package.scan import with_namespaces

IDS_PER_BLOCK = 1024
_NOTE_TYPE = "_x0000_t202"
_TYPE_REFERENCE = re.compile(r'\btype="#([^"]*)"')
_SHAPE_NUMBER = re.compile(rb'(?<=id="_x0000_s)\d+')
_CONTROL_NUMBER = re.compile(r'\b(?:id|spid)="_x0000_s(\d+)"')
_ID_MAP = re.compile(rb'(<(?:[\w.-]+:)?idmap\b[^>]*\bdata=")[^"]*"')
_LAYOUT = re.compile(r"<(?:[\w.-]+:)?shapelayout\b")


def preserved_shapes(document: Drawing) -> list[str]:
    """What a VML drawing holds besides the note boxes: the layout, shape types and shapes."""
    if not document.shapes:
        return []
    used = {i for shape in document.shapes for i in _TYPE_REFERENCE.findall(shape)} - {_NOTE_TYPE}
    types = [xml for i, xml in document.types.items() if i in used]
    return document.layouts + types + document.shapes


def _numbers(shapes: list[str]) -> set[int]:
    return {int(n) for shape in shapes for n in _CONTROL_NUMBER.findall(shape)}


def _block(number: int) -> int:
    return (number - 1) // IDS_PER_BLOCK


def _id_map(xml: bytes, blocks: set[int]) -> bytes:
    data = ",".join(map(str, sorted(blocks))).encode()
    return _ID_MAP.sub(lambda m: m[1] + data + b'"', xml, count=1)


class Blocks:
    """Reserve controls' blocks first, even for sheets that come after the notes."""

    def __init__(self, drawings: Iterable[list[str]]) -> None:
        taken = {_block(i) for shapes in drawings for i in _numbers(shapes)}
        self.free = (i for i in count(1) if i not in taken)

    def number(self, written: bytes, controls: set[int]) -> bytes:
        """Number openpyxl's note shapes within the drawing's blocks and list them in idmap."""
        blocks = {_block(n) for n in controls}
        last = max(controls, default=0)

        def assign(_: re.Match[bytes]) -> bytes:
            nonlocal last
            if last % IDS_PER_BLOCK == 0:
                block = next(self.free)
                blocks.add(block)
                last = block * IDS_PER_BLOCK
            last += 1
            return str(last).encode()

        numbered = _SHAPE_NUMBER.sub(assign, written)
        return _id_map(numbered, blocks)


def merge(
    written: bytes | None, preserved: list[str], namespaces: dict[str, str], blocks: Blocks
) -> bytes:
    """Merge controls only after numbering the new notes. Other parts name controls by id."""
    items = [with_namespaces(item, namespaces) for item in preserved]
    controls = _numbers(items)
    if written is None:
        xml = f"<xml>{''.join(items)}</xml>".encode()
        return _id_map(xml, {_block(i) for i in controls})
    written = blocks.number(written, controls)
    additions = "".join(item for item in items if not _LAYOUT.match(item))
    if not additions:
        return written
    close = written.rindex(b"</xml>")
    return written[:close] + additions.encode() + written[close:]
