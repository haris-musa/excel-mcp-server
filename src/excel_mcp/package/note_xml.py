"""Index note boxes and rich text in their original XML, without re-serializing them."""

from dataclasses import dataclass, field
from xml.parsers import expat

from excel_mcp.package.scan import declared_uri, parse_xml, start_tag, with_namespaces

_EXCEL = "urn:schemas-microsoft-com:office:excel "
_FIELDS = {_EXCEL + name: name for name in ("Row", "Column", "Anchor")}
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main "
Place = tuple[int, int]


@dataclass(slots=True)
class Box:
    """Spans of the contents of the ClientData fields, relative to the start of the box."""

    start: int
    end: int
    id: str
    type: str
    place: Place
    anchor: tuple[int, ...]
    spans: dict[str, tuple[int, int]]


@dataclass
class Drawing:
    namespaces: dict[str, str] = field(default_factory=dict)
    boxes: list[Box] = field(default_factory=list)
    types: dict[str, str] = field(default_factory=dict)
    layouts: list[str] = field(default_factory=list)
    shapes: list[str] = field(default_factory=list)
    close: int = 0


def drawing(data: bytes) -> Drawing:
    """Index a drawing once. Only a shape's own ClientData identifies a note."""
    result = Drawing()
    parser = expat.ParserCreate(namespace_separator=" ")
    depth = first = content = 0
    shape: dict[str, str] = {}
    values: dict[str, str] = {}
    spans: dict[str, tuple[int, int]] = {}
    note = client = False
    chars: list[str] = []

    def declaration(prefix: str | None, uri: str | None) -> None:
        if depth == 0:
            result.namespaces[prefix or ""] = declared_uri(uri)

    def start(name: str, attrs: dict[str, str]) -> None:
        nonlocal depth, first, shape, note, client, content, spans
        depth += 1
        if depth == 2:
            first, shape = parser.CurrentByteIndex, attrs
            note = False
        elif depth == 3 and name == _EXCEL + "ClientData" and attrs.get("ObjectType") == "Note":
            note = client = True
            values.clear()
            spans = {}
        elif depth == 4 and client and name in _FIELDS:
            content = start_tag(data, parser.CurrentByteIndex).end()
            chars.clear()
            parser.CharacterDataHandler = chars.append

    def end(name: str) -> None:
        nonlocal depth, client
        depth -= 1
        if depth == 3 and client and name in _FIELDS:
            parser.CharacterDataHandler = None
            key = _FIELDS[name]
            values[key] = "".join(chars).strip()
            spans[key] = content - first, parser.CurrentByteIndex - first
        elif depth == 2:
            client = False
        elif depth == 1:
            index = parser.CurrentByteIndex
            if note:
                last = data.index(b">", index) + 1
                result.boxes.append(
                    Box(
                        first,
                        last,
                        shape.get("id", ""),
                        shape.get("type", "").removeprefix("#"),
                        _place(values),
                        _anchor(values),
                        spans,
                    )
                )
            else:
                local = name.rpartition(" ")[2]
                last = _end(data, first, index)
                xml = data[first:last].decode()
                if local == "shapetype":
                    result.types[shape["id"]] = xml
                elif local == "shapelayout":
                    result.layouts.append(xml)
                elif local == "shape":
                    result.shapes.append(xml)
        elif depth == 0:
            result.close = parser.CurrentByteIndex

    parser.StartNamespaceDeclHandler = declaration
    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parse_xml(parser, data)
    return result


def _end(data: bytes, first: int, index: int) -> int:
    tag = start_tag(data, first)
    return index if tag[0].endswith(b"/>") else data.index(b">", index) + 1


def _place(values: dict[str, str]) -> Place:
    row, column = values.get("Row", ""), values.get("Column", "")
    if not (row.isdecimal() and column.isdecimal()):
        return 0, 0
    return int(row) + 1, int(column) + 1


def _anchor(values: dict[str, str]) -> tuple[int, ...]:
    parts = values.get("Anchor", "").split(",")
    if len(parts) != 8:
        return ()
    try:
        return tuple(map(int, parts))
    except ValueError:
        return ()


def texts(data: bytes) -> dict[str, str]:
    """The text elements by cell, including prefixes inherited from the comment list."""
    parser = expat.ParserCreate(namespace_separator=" ")
    result: dict[str, str] = {}
    scopes: list[dict[str, str]] = [{}]
    declarations: dict[str, str] = {}
    first = 0
    ref = ""

    def declaration(prefix: str | None, uri: str | None) -> None:
        declarations[prefix or ""] = declared_uri(uri)

    def start(name: str, attrs: dict[str, str]) -> None:
        nonlocal first, ref
        if len(scopes) == 3 and name == _MAIN + "comment":
            ref = attrs["ref"]
        if len(scopes) == 4 and ref and name == _MAIN + "text":
            first = parser.CurrentByteIndex
        scopes.append(scopes[-1] | declarations if declarations else scopes[-1])
        declarations.clear()

    def end(name: str) -> None:
        nonlocal ref
        scopes.pop()
        if len(scopes) == 4 and ref and name == _MAIN + "text":
            last = _end(data, first, parser.CurrentByteIndex)
            xml = data[first:last].decode()
            result[ref] = with_namespaces(xml, scopes[-1]) if ":" in xml else xml
        elif len(scopes) == 3:
            ref = ""

    parser.StartNamespaceDeclHandler = declaration
    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parse_xml(parser, data)
    return result
