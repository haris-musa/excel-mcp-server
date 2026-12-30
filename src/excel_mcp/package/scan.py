"""Splitting XML documents into their top-level elements without re-serializing them.

Preserved content is carried as the exact text Excel wrote. Parsing and serializing it
again would drop namespace declarations that only ``mc:Ignorable`` refers to, which makes
Excel reject the file.
"""

import re
from dataclasses import dataclass
from html import unescape
from xml.parsers import expat
from xml.sax.saxutils import escape

from excel_mcp.errors import WorkbookError

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_START_TAG = re.compile(rb"<[^\s>/]+(?:\s+[^\s=>/]+\s*=\s*(?:\"[^\"]*\"|'[^']*'))*\s*/?>")
_ROOT = re.compile(rb"<[A-Za-z_][^\s>/]*")
_NAME = re.compile(r"<([^\s>/]+)")
_DECLARED = re.compile(r"xmlns(?::([\w.-]+))?\s*=\s*\"([^\"]*)\"")
_ATTRIBUTE = re.compile(r"""([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""")
_REL_ATTRIBUTE = re.compile(r"""(?<=[\s"'])([\w.-]+):([\w.-]+)(\s*=\s*)(["'])([^"']*)\4""")


_IN_ATTRIBUTE = {'"': "&quot;", "\n": "&#10;", "\r": "&#13;", "\t": "&#9;"}


@dataclass(frozen=True)
class Child:
    """A top-level element: its namespace, names and the byte span it occupies."""

    uri: str
    local: str
    qname: str
    start: int
    end: int


@dataclass(frozen=True)
class Scan:
    """``namespaces`` are escaped, ready to be declared again on what is cut out of the document."""

    data: bytes | bytearray
    uri: str
    local: str
    namespaces: dict[str, str]
    root_tag: tuple[int, int]
    close_tag: int
    children: list[Child]

    def raw(self, child: Child) -> str:
        return self.data[child.start : child.end].decode("utf-8")


def scan(data: bytes | bytearray, skip: str | None = None) -> Scan:
    """Locate the root element and each of its children.

    ``skip`` names a child (``sheetData``) to jump over instead of parsing: it can be
    hundreds of megabytes, and it is neither listed nor needed.
    """
    first = _ROOT.search(data)
    root = _START_TAG.match(data, first.start()) if first else None
    closing = data.rfind(f"</{skip}>".encode()) if skip else -1
    if root is None or closing < 0:
        return _scan(data, bytes(data) if isinstance(data, bytearray) else data, 0)
    tail = closing + len(skip or "") + 3
    return _scan(data, bytes(data[: root.end()]) + bytes(data[tail:]), tail - root.end())


def _scan(data: bytes | bytearray, document: bytes, shift: int) -> Scan:
    parser = expat.ParserCreate(namespace_separator=" ")
    namespaces: dict[str, str] = {}
    children: list[Child] = []
    state = {"depth": 0, "root": "", "start": 0, "root_tag": (0, 0), "close": 0}

    def declaration(prefix: str | None, uri: str | None) -> None:
        if state["depth"] == 0:
            namespaces[prefix or ""] = declared_uri(uri)

    def start(name: str, _attributes: dict[str, str]) -> None:
        index = parser.CurrentByteIndex
        if state["depth"] == 0:
            tag = _START_TAG.match(document, index)
            state.update(root=name, root_tag=(index, tag.end() if tag else index))
        elif state["depth"] == 1:
            state["start"] = index
        state["depth"] += 1

    def end(name: str) -> None:
        index = parser.CurrentByteIndex
        state["depth"] -= 1
        if state["depth"] == 1:
            children.append(_child(document, name, state["start"], index, shift))
        elif state["depth"] == 0:
            state["close"] = index + shift

    parser.StartNamespaceDeclHandler = declaration
    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parse_xml(parser, document)
    uri, _, local = state["root"].rpartition(" ")
    return Scan(data, uri, local, namespaces, state["root_tag"], state["close"], children)


def declared_uri(uri: str | None) -> str:
    """A namespace as it is written in the attribute that declares it."""
    return escape(uri or "", _IN_ATTRIBUTE)


def parse_xml(parser: expat.XMLParserType, document: bytes) -> None:
    """Parse a workbook part using the supplied element handlers."""

    def reject_dtd(*_: object) -> None:
        raise WorkbookError("XML documents with a DOCTYPE declaration are not supported.")

    parser.StartDoctypeDeclHandler = reject_dtd
    try:
        parser.Parse(document, True)
    except (expat.ExpatError, LookupError, ValueError) as error:  # or an unknown encoding
        raise WorkbookError(f"A part of the workbook is not well-formed XML ({error}).") from None


def start_tag(data: bytes, index: int) -> re.Match[bytes]:
    """The start tag at ``index``, where a parser found an element."""
    tag = _START_TAG.match(data, index)
    if tag is None:
        raise WorkbookError("A part of the workbook is not well-formed XML.")
    return tag


def _child(document: bytes, name: str, start: int, end_index: int, shift: int) -> Child:
    uri, _, local = name.rpartition(" ")
    tag = start_tag(document, start)
    # For <a/> expat reports the end of the tag; otherwise the start of </a>.
    end = tag.end() if tag.group(0).endswith(b"/>") else document.index(b">", end_index) + 1
    qname = _NAME.match(document[start : start + 200].decode("utf-8", "ignore"))
    return Child(uri, local, qname.group(1) if qname else local, start + shift, end + shift)


def scan_fragment(xml: str, namespaces: dict[str, str]) -> Scan:
    """Scan a preserved element on its own: its children are the ones listed."""
    return scan(with_namespaces(xml, namespaces).encode())


def used_prefixes(xml: str) -> set[str]:
    """Prefixes that element and attribute names in the text carry."""
    return set(re.findall(r"[<\s/]([A-Za-z_][\w.-]*):[\w.-]+", xml))


def with_namespaces(xml: str, namespaces: dict[str, str]) -> str:
    """Declare, on the element's own start tag, the prefixes it uses but does not declare."""
    tag = start_tag(xml.encode(), 0)[0].decode()
    declared = {prefix for prefix, _ in _DECLARED.findall(tag)}
    required = " ".join(re.findall(r'Requires="([^"]*)"', xml)).split()
    wanted = used_prefixes(xml) | set(required)
    missing = sorted(p for p in wanted if p in namespaces and p not in declared)
    declarations = "".join(f' xmlns{":" + p if p else ""}="{namespaces[p]}"' for p in missing)
    closing = len(tag) - (2 if tag.endswith("/>") else 1)
    return xml[:closing] + declarations + xml[closing:] if declarations else xml


def relationship_ids(xml: str, scope: dict[str, str]) -> set[str]:
    """Values of the attributes in the relationships namespace (``r:id``, ``r:embed``, ...)."""
    prefixes = _relationship_prefixes(xml, scope)
    return {
        unescape(m[5]) for m in _REL_ATTRIBUTE.finditer(xml) if _names_relationship(m, prefixes)
    }


def remap_relationship_ids(xml: str, mapping: dict[str, str], scope: dict[str, str]) -> str:
    prefixes = _relationship_prefixes(xml, scope)

    def replace(match: re.Match[str]) -> str:
        key = unescape(match[5])
        if not _names_relationship(match, prefixes) or key not in mapping:
            return match[0]
        return f"{match[1]}:{match[2]}{match[3]}{match[4]}{mapping[key]}{match[4]}"

    return _REL_ATTRIBUTE.sub(replace, xml)


def _names_relationship(match: re.Match[str], prefixes: set[str]) -> bool:
    """Whether an attribute holds a relationship id: ``r:id``, or ``o:relid`` of VML."""
    return match[1] in prefixes or match[2] == "relid"


def _relationship_prefixes(xml: str, scope: dict[str, str]) -> set[str]:
    known = {**scope, **dict(_DECLARED.findall(xml))}
    return {prefix for prefix, uri in known.items() if uri == REL_NS and prefix}


def attributes(tag: str) -> dict[str, str]:
    """The attributes of a start tag, unescaped."""
    return {m[1]: unescape(m[2] if m[2] is not None else m[3]) for m in _ATTRIBUTE.finditer(tag)}


def tags(document: Scan, name: str) -> list[dict[str, str]]:
    """The attributes of each ``<name ...>`` start tag in a small document."""
    return [attributes(t) for t in re.findall(rf"<{name}\b[^>]*>", document.data.decode("utf-8"))]


def rel_id(values: dict[str, str], document: Scan) -> str:
    """The relationship id (``r:id``) among the attributes of a tag of ``document``.

    The prefix may be declared on the root or on the tag itself: openpyxl writes
    ``<sheet xmlns:r="..." r:id="...">`` when lxml is installed.
    """
    own = {name[6:]: uri for name, uri in values.items() if name.startswith("xmlns:")}
    scope = {**document.namespaces, **own}
    prefixes = [prefix for prefix, uri in scope.items() if uri == REL_NS and prefix]
    return next((values[f"{p}:id"] for p in prefixes if f"{p}:id" in values), "")


_ROOT_TAG = re.compile(r"<[A-Za-z_][^\s>/]*[^>]*?(/?)>")
_IGNORABLE = re.compile(r'(\b[\w.-]+:Ignorable=")([^"]*)(")')


def root_scope(xml: str) -> tuple[dict[str, str], set[str]]:
    """The prefixes the root element declares, and those it lists in ``mc:Ignorable``."""
    tag = _ROOT_TAG.search(xml)
    text = tag[0] if tag else ""
    ignorable = _IGNORABLE.search(text)
    return dict(_DECLARED.findall(text)), set(ignorable[2].split()) if ignorable else set()


def declare_in_root(xml: str, declarations: dict[str, str], ignorable: set[str]) -> str:
    """Declare prefixes on the root element where it lacks them, and list the ``ignorable`` ones
    in its ``mc:Ignorable``. Needed whenever content moves into a part whose root does not know
    the prefixes it uses: Excel rejects a prefix that is not declared."""
    tag = _ROOT_TAG.search(xml)
    assert tag is not None
    text, declared = tag[0], dict(_DECLARED.findall(tag[0]))
    missing = {p: u for p, u in declarations.items() if p and declared.get(p) != u}
    found = _IGNORABLE.search(text)
    unlisted = sorted(ignorable - (set(found[2].split()) if found else set()))
    if unlisted and not found and "mc" not in declared and "mc" not in missing:
        missing["mc"] = MC_NS
    if found and unlisted:
        text = _IGNORABLE.sub(lambda m: f"{m[1]}{' '.join([*m[2].split(), *unlisted])}{m[3]}", text)
    elif unlisted:
        text = text.replace(" ", f' mc:Ignorable="{" ".join(unlisted)}" ', 1)
    added = "".join(f' xmlns:{p}="{u}"' for p, u in sorted(missing.items()))
    closing = len(text) - 2 if tag[1] else len(text) - 1
    return xml[: tag.start()] + text[:closing] + added + text[closing:] + xml[tag.end() :]
