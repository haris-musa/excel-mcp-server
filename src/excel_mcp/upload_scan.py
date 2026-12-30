"""Streaming safety scan of uploaded workbook packages.

An uploaded file is stored unchanged, so everything in its zip is checked here
rather than only what openpyxl would load: every entry is parsed as XML in
constant memory, whatever its name and however its content starts, and searched
for formulas. Packages are refused when their entries could escape a folder or
shadow each other, when they expand beyond the limits, or when they declare
data connections, query tables, Power Query queries or external links, which
fetch remote data.
"""

import io
import posixpath
import re
import zipfile
import zlib
from collections.abc import Iterator
from typing import IO, NamedTuple
from urllib.parse import unquote
from xml.etree import ElementTree

from excel_mcp import upload_vml
from excel_mcp.config import Limits
from excel_mcp.errors import InvalidArgumentError, LimitExceededError, UnsafeFormulaError
from excel_mcp.links import is_allowed_address
from excel_mcp.zip_limits import check_expansion, check_ratio, too_large

# These elements hold formulas: cell formulas and chart or sparkline references
# ("f"), rule formulas, table column formulas and defined names.
_FORMULA_ELEMENTS = frozenset(
    {
        "f",
        "formula",
        "formula1",
        "formula2",
        "calculatedColumnFormula",
        "totalsRowFormula",
        "definedName",
    }
)
_PIVOT_FORMULA_ELEMENTS = frozenset({"cacheField", "calculatedItem"})
_CONTROL_LINKS = ("fmlaLink", "fmlaRange", "fmlaGroup", "fmlaTxbx")
# Shapes and form controls name the macro they run and the cells they show or fill.
_MACRO_ATTRIBUTES = ("macro", "fmlaMacro")
_CELL_ATTRIBUTES = ("textlink", "linkedCell", "listFillRange")
# Excel saves a macro of the workbook itself as its name, or as [0]!name.
_LOCAL_MACRO = re.compile(r"(?:\[0\]!)?[\w.]*")
_CONTENT_TYPES = "[content_types].xml"
# Namespaces whose formulas Excel evaluates: SpreadsheetML (and its 2009-2016 extensions: x14,
# x15, slicers, timelines), the Excel macro namespace "xm", charts and Excel 2016 charts.
# "Strict Open XML" workbooks have the purl.oclc.org ones.
_EXCEL_NAMESPACES = (
    "http://schemas.openxmlformats.org/spreadsheetml/",
    "http://schemas.microsoft.com/office/spreadsheetml/",
    "http://schemas.microsoft.com/office/excel/",
    "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "http://schemas.microsoft.com/office/drawing/",
    "http://purl.oclc.org/ooxml/spreadsheetml/",
    "http://purl.oclc.org/ooxml/drawingml/chart",
)
_EXCEL_TYPES = ("spreadsheetml", "drawingml.chart", "vnd.ms-office", "vnd.ms-excel")
_MAX_ENTRIES = 10_000
_MAX_XML_DEPTH = 100
_CHUNK = 64 * 1024
_REMOTE_DATA = ("connections", "querytable", "externallink", "datamashup")
_REMOTE_DATA_ROOTS = frozenset({"connections", "queryTable", "externalLink", "DataMashup"})
# Power Query keeps its queries in a part of this name, which is binary in some files.
_DATA_MASHUP = "datamashup"
# The name Excel gives a legacy drawing. One it would read as another part (through an escape,
# a query or a fragment) would be loaded as a drawing without being checked as one.
_PLAIN_VML_NAME = re.compile(r"[^%?#\s]*\.vml", re.IGNORECASE)

# The name Excel gives a VBA project, by which macros are found and removed.
_PLAIN_VBA_NAME = re.compile(r"(?:[^%?#\s]*/)?vbaProject\.bin", re.IGNORECASE)


class Formula(NamedTuple):
    text: str
    # PivotTable formulas name fields and items, so only their safety can be checked. Every
    # other formula, form-control links included, must also be one the checker can read.
    pivot: bool = False


def scan_package(content: bytes, limits: Limits, *, check_links: bool = True) -> Iterator[Formula]:
    """Check an uploaded package and yield each formula in it; raises when it is unsafe.

    Nothing is vouched for until the iterator is exhausted.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            infos = archive.infolist()
            _check_entries(infos, limits)
            check_expansion(infos, limits)
            remaining = limits.max_unpacked_bytes
            types = _Types(check_links)
            # The content types come first: they say which parts Excel reads as its own.
            for info in sorted(infos, key=lambda i: _part_key(i.filename) != _CONTENT_TYPES):
                if info.is_dir():
                    continue
                with archive.open(info) as source:
                    entry = _Entry(source, info, limits, remaining)
                    if info.filename.casefold().endswith(".vml"):
                        if types.claims_excel(info.filename):
                            raise InvalidArgumentError(
                                f"The workbook part {info.filename} is named as a legacy "
                                "drawing but declared as another kind of part."
                            )
                        yield from _scan_vml(entry, info.filename, check_links)
                    else:
                        yield from _scan_xml(entry, info.filename, types)
                    entry.drain()
                    remaining = entry.remaining
    except (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError, RuntimeError):
        raise InvalidArgumentError(
            "The uploaded workbook is a damaged or unsupported zip."
        ) from None


def _check_entries(infos: list[zipfile.ZipInfo], limits: Limits) -> None:
    if len(infos) > _MAX_ENTRIES:
        raise LimitExceededError(f"The workbook has more than {_MAX_ENTRIES:,} parts.")
    names: set[str] = set()
    for info in infos:
        name = info.filename
        segments = name.split("/")
        if (
            "\\" in name
            or "\x00" in name
            or name.startswith("/")
            or ".." in segments
            or ":" in segments[0]
        ):
            raise InvalidArgumentError(f"The workbook has a part with an unsafe name: {name!r}.")
        # Part names are case-insensitive, so two spellings are the same part.
        if name.casefold() in names:
            raise InvalidArgumentError(f"The workbook has more than one part named {name!r}.")
        names.add(name.casefold())
        if segments[-1].casefold() == _DATA_MASHUP:
            _refuse_remote_data()


class _Entry:
    """A zip entry whose limits are enforced as it is decompressed, whatever its header says."""

    def __init__(
        self, source: IO[bytes], info: zipfile.ZipInfo, limits: Limits, remaining: int
    ) -> None:
        self._source = source
        self._compressed = info.compress_size
        self._limits = limits
        self._read = 0
        self.remaining = remaining

    def drain(self) -> None:
        while self.read():
            pass

    def read(self, size: int = _CHUNK) -> bytes:
        data = self._source.read(size)
        self._read += len(data)
        self.remaining -= len(data)
        if self.remaining < 0:
            raise too_large(self._limits)
        check_ratio(self._read, self._compressed, self._limits)
        return data


class _Types:
    """The content types a package declares, by part name and by file extension."""

    def __init__(self, check_links: bool) -> None:
        self.check_links = check_links
        self.overrides: dict[str, str] = {}
        self.defaults: dict[str, str] = {}

    def claims_excel(self, part: str) -> bool:
        return any(kind in self._declared(part) for kind in _EXCEL_TYPES)

    def claims_xml(self, part: str) -> bool:
        return part.casefold().endswith((".xml", ".rels")) or self._declared(part).endswith("xml")

    def _declared(self, part: str) -> str:
        declared = self.overrides.get(_part_key(part)) or self.defaults.get(
            part.rpartition(".")[2].casefold(), ""
        )
        return declared.partition(";")[0].strip().casefold()  # without parameters


def _part_key(name: str) -> str:
    """One spelling for a part's name, which may be escaped, relative and in any case."""
    return posixpath.normpath(unquote(name).lstrip("/")).casefold()


def _declare(declared: dict[str, str], part: str, kind: str) -> None:
    if declared.setdefault(part, kind) != kind:
        raise InvalidArgumentError(f"The workbook declares two content types for {part!r}.")


def _reads_formulas(namespace: str, claims_excel: bool) -> bool:
    """Excel evaluates formulas in its own namespaces, and in any part declared as its own."""
    return claims_excel or namespace.startswith(_EXCEL_NAMESPACES)


def _is_formula(element: ElementTree.Element, claims_excel: bool) -> bool:
    namespace, _, name = element.tag.rpartition("}")
    return name in _FORMULA_ELEMENTS and _reads_formulas(namespace.removeprefix("{"), claims_excel)


def _check_nested(formula: ElementTree.Element, child: ElementTree.Element) -> None:
    """A formula is plain text, except that some of Excel's extensions hold it in an ``xm:f``."""
    if child.tag.rpartition("}")[2] != "f" or len(formula) > 1:
        raise _unreadable_formula()


def _unreadable_formula() -> InvalidArgumentError:
    return InvalidArgumentError(
        "The workbook has a formula with other elements inside it, which cannot be checked."
    )


def _formulas(name: str, element: ElementTree.Element) -> Iterator[Formula]:
    if name in _FORMULA_ELEMENTS:
        if len(element) and ((element.text or "") + (element[0].tail or "")).strip():
            raise _unreadable_formula()
        if element.text and element.text.strip():
            yield Formula(element.text)
    # Calculated PivotTable fields and items.
    elif name in _PIVOT_FORMULA_ELEMENTS and (value := element.get("formula")):
        yield Formula(value, pivot=True)
    # Form controls name the cells and ranges they are linked to.
    elif name == "formControlPr":
        for attribute in _CONTROL_LINKS:
            if value := element.get(attribute):
                yield Formula(value)
    # Color scale, data bar and icon set thresholds can be formulas too.
    elif name == "cfvo" and (value := element.get("val")):
        yield Formula(value)


def _control_references(element: ElementTree.Element) -> Iterator[Formula]:
    for attribute in _MACRO_ATTRIBUTES:
        _check_macro(element.get(attribute, ""))
    for attribute in _CELL_ATTRIBUTES:
        if value := element.get(attribute):
            yield Formula(value)


def _check_macro(name: str) -> None:
    if not _LOCAL_MACRO.fullmatch(name.strip()):
        raise UnsafeFormulaError(
            f"The workbook runs the macro {name[:200]!r} from a shape or form control; only "
            "macros in the workbook itself can be uploaded."
        )


def _scan_xml(source: _Entry, part: str, types: _Types) -> Iterator[Formula]:
    stack: list[ElementTree.Element] = []
    claims_excel = types.claims_excel(part)
    try:
        for event, element in ElementTree.iterparse(source, events=("start", "end")):
            namespace, _, name = element.tag.rpartition("}")
            if event == "start":
                if not stack and name in _REMOTE_DATA_ROOTS:
                    _refuse_remote_data()
                if stack and _is_formula(stack[-1], claims_excel):
                    _check_nested(stack[-1], element)
                stack.append(element)
                if len(stack) > _MAX_XML_DEPTH:
                    raise LimitExceededError(f"XML in {part} is nested too deeply.")
                _check_declaration(name, element, types)
                continue
            stack.pop()
            # Excel reads these in drawings too, which are outside its formula namespaces.
            yield from _control_references(element)
            if _reads_formulas(namespace.removeprefix("{"), claims_excel):
                yield from _formulas(name, element)
            if stack and _is_formula(stack[-1], claims_excel):
                continue  # kept until the formula ends, for the text that may follow it
            # Freeing each element keeps memory flat however large the part is.
            element.clear()
            if stack:
                stack[-1].remove(element)
    except (LookupError, ValueError):
        raise InvalidArgumentError(
            f"The uploaded workbook part {part} has a text encoding that cannot be read."
        ) from None
    except ElementTree.ParseError:
        # Binary parts are not XML; a part named or declared as XML must parse, as in Excel.
        if types.claims_xml(part):
            raise InvalidArgumentError(
                f"The uploaded workbook part {part} is not valid XML."
            ) from None


def _check_declaration(name: str, element: ElementTree.Element, types: _Types) -> None:
    if name in ("Default", "Override"):
        declared = element.get("ContentType", "")
        if name == "Override":
            part = element.get("PartName", "").removeprefix("/")
            _declare(types.overrides, _part_key(part), declared)
        else:
            part = "*." + element.get("Extension", "")
            _declare(types.defaults, part[2:].casefold(), declared)
        _check_drawing_name(part, declared)
    elif name == "Relationship":
        declared = element.get("Type", "")
        _check_drawing_name(element.get("Target", ""), declared)
        _check_vba_name(element.get("Target", ""), declared)
        external = element.get("TargetMode", "").casefold() == "external"
        # Only a hyperlink may point outside the file; it is followed when the user clicks it.
        if external and not declared.casefold().endswith("/hyperlink"):
            _refuse_remote_data()
        if external and types.check_links:
            _check_link(element.get("Target", ""))
    elif name == "oleLink" or (name == "oleObject" and element.get("link")):
        _refuse_remote_data()
        return
    else:
        return
    if any(kind in declared.casefold() for kind in _REMOTE_DATA):
        _refuse_remote_data()


def _check_drawing_name(part: str, declared: str) -> None:
    """Legacy drawings are checked by their .vml name, which Excel always gives them, but Excel
    loads one by its declared type whatever its name."""
    if "vmldrawing" in declared.casefold() and not _PLAIN_VML_NAME.fullmatch(part):
        raise InvalidArgumentError(
            f"The workbook declares a legacy drawing in {part!r}, which is not named .vml as Excel "
            "names them, so it cannot be checked and cannot be uploaded."
        )


def _check_vba_name(part: str, declared: str) -> None:
    if declared.casefold().endswith("/vbaproject") and not _PLAIN_VBA_NAME.fullmatch(part):
        raise InvalidArgumentError(
            f"The workbook has its macros in {part!r}, not in vbaProject.bin as Excel names it, so "
            "it cannot be uploaded."
        )


def _scan_vml(entry: _Entry, part: str, check_links: bool) -> Iterator[Formula]:
    """Check the links, cell references and macros of a legacy drawing."""
    text = upload_vml.decode(b"".join(iter(entry.read, b"")), part)
    for target in upload_vml.links(text) if check_links else ():
        _check_link(target)
    for name, value in [*upload_vml.formulas(text), *upload_vml.control_attributes(text)]:
        if name.casefold() in ("fmlamacro", "macro"):
            _check_macro(value)
        elif value:
            yield Formula(value)


def _check_link(target: str) -> None:
    """A hyperlink may lead to a place in the workbook or to a plain web or mail address."""
    if not target.startswith("#") and not is_allowed_address(target):
        raise UnsafeFormulaError(
            f"The workbook has a hyperlink to {target[:200]!r}, which is not allowed: only "
            "http://, https:// and mailto: links without credentials, and places in the "
            "workbook, can be uploaded."
        )


def _refuse_remote_data() -> None:
    raise UnsafeFormulaError(
        "Workbooks with data connections, query tables, linked objects or links to other "
        "workbooks or files cannot be uploaded, because they reach outside the file."
    )
