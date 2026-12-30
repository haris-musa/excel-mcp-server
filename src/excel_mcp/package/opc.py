"""The Open Packaging Conventions: relationships, content types and the zip container."""

import io
import posixpath
import re
import shutil
import zipfile
from collections.abc import Callable
from copy import copy
from dataclasses import dataclass
from itertools import count
from typing import IO
from xml.sax.saxutils import quoteattr

from excel_mcp.errors import WorkbookError
from excel_mcp.package.scan import attributes, scan

RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CONTENT_TYPES = "[Content_Types].xml"
XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_STREAM_CHUNK = 1 << 18

Writer = Callable[[IO[bytes]], None]


@dataclass
class Rel:
    """A relationship; ``target`` is a part name, or a URL or a place in the workbook
    (``#Sheet1!A1``) when ``external``."""

    id: str
    type: str
    target: str
    external: bool = False


def rels_name(part: str) -> str:
    """The part holding the relationships of ``part`` ('' is the package itself)."""
    directory, _, name = part.rpartition("/")
    return f"{directory}/_rels/{name}.rels" if directory else f"_rels/{name}.rels"


def resolve(source: str, target: str) -> str:
    """The part name a relationship target points to, relative to its source part."""
    if target.startswith("/"):
        name = posixpath.normpath(target[1:])
    else:
        name = posixpath.normpath(posixpath.join(posixpath.dirname(source), target))
    if name.startswith("../") or name == "..":
        raise WorkbookError(f"A relationship of {source or 'the package'} leaves the package.")
    return name


def parse_rels(source: str, data: bytes) -> list[Rel]:
    document = scan(data)
    rels = []
    for child in document.children:
        values = attributes(document.raw(child))
        target = values["Target"]
        external = values.get("TargetMode", "").casefold() == "external" or target.startswith("#")
        rels.append(
            Rel(
                values["Id"],
                values["Type"],
                target if external else resolve(source, target),
                external,
            )
        )
    return rels


def write_rels(rels: list[Rel]) -> bytes:
    lines = [f'<Relationships xmlns="{RELS_NS}">']
    for rel in rels:
        target = rel.target if rel.external else "/" + rel.target
        # Excel writes a place in the workbook without a mode.
        mode = ' TargetMode="External"' if rel.external and not target.startswith("#") else ""
        lines.append(
            f"<Relationship Id={quoteattr(rel.id)} Type={quoteattr(rel.type)} "
            f"Target={quoteattr(target)}{mode}/>"
        )
    lines.append("</Relationships>")
    return (XML_DECLARATION + "".join(lines)).encode()


def free_ids(rels: list[Rel]) -> Callable[[str], str]:
    """A function that gives, for each id wanted, that id if it is a free ``rIdN`` and else the
    first free one, and then counts it as taken. Many calls cost no more than one scan."""
    taken = {rel.id for rel in rels}
    numbers = count(1)

    def allocate(wanted: str) -> str:
        if re.fullmatch(r"rId\d+", wanted) and wanted not in taken:
            chosen = wanted
        else:
            chosen = next(f"rId{n}" for n in numbers if f"rId{n}" not in taken)
        taken.add(chosen)
        return chosen

    return allocate


def free_id(rels: list[Rel], wanted: str) -> str:
    return free_ids(rels)(wanted)


class ContentTypes:
    """The ``[Content_Types].xml`` of a package."""

    def __init__(self, data: bytes) -> None:
        self.defaults: dict[str, str] = {}
        self.overrides: dict[str, str] = {}
        document = scan(data)
        for child in document.children:
            values = attributes(document.raw(child))
            if child.local == "Default":
                self.defaults[values["Extension"].casefold()] = values["ContentType"]
            elif child.local == "Override":
                self.overrides[values["PartName"].lstrip("/")] = values["ContentType"]

    def of(self, part: str) -> str | None:
        extension = posixpath.splitext(part)[1].lstrip(".").casefold()
        return self.overrides.get(part) or self.defaults.get(extension)

    def declare(self, part: str, content_type: str, by_default: bool = False) -> None:
        """Make ``part`` have ``content_type``; ``by_default`` files its extension under it."""
        extension = posixpath.splitext(part)[1].lstrip(".").casefold()
        if by_default and extension and extension not in self.defaults:
            self.defaults[extension] = content_type
        if self.of(part) != content_type:
            self.overrides[part] = content_type

    def to_bytes(self) -> bytes:
        lines = [f'<Types xmlns="{TYPES_NS}">']
        for extension, content_type in self.defaults.items():
            lines.append(
                f"<Default Extension={quoteattr(extension)} ContentType={quoteattr(content_type)}/>"
            )
        for part, content_type in self.overrides.items():
            lines.append(
                f"<Override PartName={quoteattr('/' + part)} "
                f"ContentType={quoteattr(content_type)}/>"
            )
        lines.append("</Types>")
        return (XML_DECLARATION + "".join(lines)).encode()


class Package:
    """A zip package held in memory, with edits applied on top of it.

    Relationships and content types are edited as objects and written once, by `to_bytes`.
    """

    def __init__(self, data: bytes) -> None:
        self._source = zipfile.ZipFile(io.BytesIO(data))
        self._source_names = set(self._source.namelist())
        self._changes: dict[str, bytes | Writer] = {}
        self._rels: dict[str, list[Rel]] = {}
        self.content_types = ContentTypes(self.read(CONTENT_TYPES))

    def names(self) -> set[str]:
        return self._source_names | set(self._changes)

    def exists(self, name: str) -> bool:
        return name in self._changes or name in self._source_names

    def read(self, name: str) -> bytes:
        content = self._changes.get(name)
        if content is None:
            return self._source.read(name)
        if isinstance(content, bytes):
            return content
        stream = io.BytesIO()
        content(stream)
        return stream.getvalue()

    def write(self, name: str, data: bytes) -> None:
        self._changes[name] = data

    def write_stream(self, name: str, writer: Writer) -> None:
        """Replace or add ``name`` by streaming its bytes directly into the output zip."""
        self._changes[name] = writer

    def rels(self, part: str) -> list[Rel]:
        """The relationships of a part, as a list that is saved when the package is."""
        if part not in self._rels:
            name = rels_name(part)
            self._rels[part] = parse_rels(part, self.read(name)) if self.exists(name) else []
        return self._rels[part]

    def unique_name(self, wanted: str) -> str:
        """``wanted``, or the same name with the next free number in it."""
        if not self.exists(wanted):
            return wanted
        match = re.fullmatch(r"(.*?)(\d*)(\.[^./]*)?", wanted)
        stem, number, extension = match.groups() if match else (wanted, "", "")
        counter = int(number or 0) + 1
        while self.exists(f"{stem}{counter}{extension or ''}"):
            counter += 1
        return f"{stem}{counter}{extension or ''}"

    def to_bytes(self) -> bytes:
        for part, rels in self._rels.items():
            name = rels_name(part)
            if rels:
                self._changes[name] = write_rels(rels)
            elif self.exists(name):
                self._changes[name] = b""
        self._changes[CONTENT_TYPES] = self.content_types.to_bytes()
        output = io.BytesIO()
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
            for info in self._source.infolist():
                content = self._changes.get(info.filename)
                if content is not None:
                    _add(target, info.filename, content)
                else:
                    with self._source.open(info) as part, target.open(copy(info), "w") as copied:
                        shutil.copyfileobj(part, copied, _STREAM_CHUNK)
            for name, content in self._changes.items():
                if name not in self._source_names:
                    _add(target, name, content)
        return output.getvalue()


def _add(target: zipfile.ZipFile, name: str, content: bytes | Writer) -> None:
    """Add a part; empty content is a removed part."""
    if isinstance(content, bytes):
        if content:
            target.writestr(name, content)
        return
    with target.open(name, "w", force_zip64=True) as stream:
        content(stream)
