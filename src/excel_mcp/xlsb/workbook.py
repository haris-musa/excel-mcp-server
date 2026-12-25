"""The workbook, styles and shared strings of an .xlsb file."""

import io
import zipfile
from collections.abc import Iterator
from pathlib import Path
from typing import IO, Literal, NamedTuple

from openpyxl import Workbook
from openpyxl.chartsheet import Chartsheet
from openpyxl.packaging.core import DocumentProperties
from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.utils.datetime import MAC_EPOCH
from openpyxl.workbook.properties import CalcProperties
from openpyxl.workbook.protection import DocumentSecurity
from openpyxl.xml.functions import fromstring

from excel_mcp.package.opc import REL_BASE, Rel, parse_rels, rels_name
from excel_mcp.package.properties import CORE_PART, forget_default_creator
from excel_mcp.xlsb.records import DamagedError, Fields, read_records
from excel_mcp.xlsb.worksheet import BinaryWorksheet, CellFormat

_SHARED_STRING = 19
_NAME = 39
_FORMAT = 44
_CELL_FORMAT = 47
_WORKBOOK_PROPERTIES = 153
_SHEET = 156
_CALCULATION = 157
_VIEW = 158
_BOOK_PROTECTION = 534
_BEGIN_CELL_FORMATS = 617
_END_CELL_FORMATS = 618

BINARY_WORKBOOK = b"\x83\x01\x00"
"""What a binary workbook part starts with: record 131, without data."""
# Excel's limit. The time openpyxl takes to classify a format grows with the square of its length.
_MAX_FORMAT_LENGTH = 255
# The methods that the packaging standard allows.
_COMPRESSIONS = {zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED}

SheetState = Literal["visible", "hidden", "veryHidden"]
_STATES: tuple[SheetState, ...] = ("visible", "hidden", "veryHidden")
_CALCULATION_MODES: tuple[Literal["manual", "auto", "autoNoTable"], ...] = (
    "manual",
    "auto",
    "autoNoTable",
)


class SheetEntry(NamedTuple):
    """A sheet as the workbook part lists it; ``rel_id`` leads to its own part."""

    name: str
    rel_id: str | None
    state: SheetState


class BinaryWorkbook(Workbook):
    """An .xlsb workbook with the interface of an openpyxl workbook opened with ``read_only``
    and ``data_only``. The archive stays open, because the sheets are read from it when used."""

    _read_only = True
    _data_only = True

    def __init__(self, archive: zipfile.ZipFile) -> None:
        super().__init__()
        self.archive = archive
        self._sheets = []
        self.properties = DocumentProperties()
        if CORE_PART in archive.namelist():
            core = fromstring(archive.read(CORE_PART))
            self.properties = DocumentProperties.from_tree(core)  # pyright: ignore[reportArgumentType]
        self.calculation = None  # openpyxl's default asks for a full calculation
        self.formats = [CellFormat.of("General")]
        """The cell formats, by the index that cells use."""
        self.unlisted_names = 0
        """Defined names that Excel's Name Manager shows, whose formulas are not read."""
        self.partly_calculated = False
        """Whether the file was saved before all its formulas were calculated."""
        self._read()

    def close(self) -> None:
        self.archive.close()

    def _read(self) -> None:
        main = next((r for r in _rels(self.archive, "") if r.type == _type("officeDocument")), None)
        if main is None:
            raise DamagedError("the package names no workbook")
        rels = {rel.id: rel for rel in _rels(self.archive, main.target)}
        document = self.archive.read(main.target)
        active = self._read_settings(document)
        parts = {rel.type: rel.target for rel in rels.values()}
        if styles := parts.get(_type("styles")):
            self.formats = _cell_formats(self.archive.read(styles))
        shared = parts.get(_type("sharedStrings"))
        strings = _shared_strings(self.archive, shared) if shared else []
        self._add_sheets(sheet_entries(document), rels, strings, active)

    def _add_sheets(
        self, entries: list[SheetEntry], rels: dict[str, Rel], strings: list[str], active: int
    ) -> None:
        for index, entry in enumerate(entries):
            if entry.rel_id is None:  # an Excel 5 macro module, which has no part
                continue
            if entry.rel_id not in rels:
                raise DamagedError(f"sheet {entry.name!r} has no part")
            rel = rels[entry.rel_id]
            if rel.type == _type("chartsheet"):
                sheet = Chartsheet(parent=self, title=entry.name)
            else:
                sheet = BinaryWorksheet(self, entry.name, rel.target, strings)
            sheet.sheet_state = entry.state
            if index == active:
                self._active_sheet_index = len(self._sheets)
            self._sheets.append(sheet)

    def _read_settings(self, document: bytes) -> int:
        """Read everything but the sheets, and return the position of the active one."""
        active: int | None = None
        for kind, data in _records(document):
            fields = Fields(data)
            if kind == _WORKBOOK_PROPERTIES:
                if fields.uint32() & 1:
                    self.epoch = MAC_EPOCH
            elif kind == _VIEW and active is None:
                fields.skip(24)  # the window's place and size, and the first tab shown
                active = fields.uint32()
            elif kind == _CALCULATION:
                self._read_calculation(fields)
            elif kind == _BOOK_PROTECTION:
                fields.skip(4)  # password hashes
                self.security = DocumentSecurity(lockStructure=bool(fields.uint16() & 1))
            elif kind == _NAME:
                flags = fields.uint32()
                hidden, built_in = flags & 1, flags & 1 << 5
                self.unlisted_names += not (hidden or built_in)
        return active or 0

    def _read_calculation(self, fields: Fields) -> None:
        fields.skip(4)  # the version of the calculation engine
        mode, count = fields.uint32(), fields.uint32()
        if mode >= len(_CALCULATION_MODES):
            raise DamagedError(f"calculation mode {mode} does not exist")
        delta = fields.double()
        fields.skip(4)  # threads
        flags = fields.uint16()
        self.calculation = CalcProperties(
            calcMode=_CALCULATION_MODES[mode],
            fullCalcOnLoad=bool(flags & 1),
            iterate=bool(flags & 1 << 2),
            iterateCount=count,
            iterateDelta=delta,
        )
        self.partly_calculated = bool(flags & 1 << 4)


def load_binary(path: Path) -> BinaryWorkbook:
    archive = zipfile.ZipFile(path)
    try:
        if any(info.compress_type not in _COMPRESSIONS for info in archive.infolist()):
            raise DamagedError("it is compressed with a method that workbooks do not use")
        workbook = BinaryWorkbook(archive)
        forget_default_creator(workbook, path)
        return workbook
    except Exception:
        archive.close()
        raise


def is_binary_package(source: Path | IO[bytes]) -> bool:
    """Whether a package holds a binary workbook, by the name Excel gives it, whatever the file's
    own name says. Nothing is unpacked, so this is safe before any limit is checked."""
    with zipfile.ZipFile(source) as archive:
        return "xl/workbook.bin" in archive.namelist()


def sheet_entries(document: bytes) -> list[SheetEntry]:
    """The sheets that a binary workbook part lists, in the order of their tabs."""
    entries = []
    for kind, data in _records(document):
        if kind != _SHEET:
            continue
        fields = Fields(data)
        state = fields.uint32()
        if state >= len(_STATES):
            raise DamagedError(f"sheet state {state} does not exist")
        fields.skip(4)  # an id for change tracking
        rel_id = fields.nullable_text()
        entries.append(SheetEntry(fields.text(), rel_id, _STATES[state]))
    return entries


def _records(document: bytes) -> Iterator[tuple[int, bytes]]:
    if not document.startswith(BINARY_WORKBOOK):
        raise DamagedError("its content is not in the binary format; is it an .xlsx file?")
    return read_records(io.BytesIO(document))


def _shared_strings(archive: zipfile.ZipFile, part: str) -> list[str]:
    """The texts that cells refer to by index, without their formatting."""
    with archive.open(part) as source:
        return [
            Fields(data, 1).text() for kind, data in read_records(source) if kind == _SHARED_STRING
        ]


def _cell_formats(styles: bytes) -> list[CellFormat]:
    codes = dict(BUILTIN_FORMATS)
    known: dict[str, CellFormat] = {}
    formats = []
    in_cell_formats = False
    for kind, data in read_records(io.BytesIO(styles)):
        fields = Fields(data)
        if kind == _FORMAT:
            number = fields.uint16()
            codes[number] = fields.text()
            if len(codes[number]) > _MAX_FORMAT_LENGTH:
                raise DamagedError(f"number format {number} is too long")
        elif kind in (_BEGIN_CELL_FORMATS, _END_CELL_FORMATS):
            in_cell_formats = kind == _BEGIN_CELL_FORMATS
        elif kind == _CELL_FORMAT and in_cell_formats:
            fields.skip(2)  # the cell style it belongs to
            code = codes.get(fields.uint16(), "General")
            if code not in known:
                known[code] = CellFormat.of(code)
            formats.append(known[code])
    return formats


def _rels(archive: zipfile.ZipFile, part: str) -> list[Rel]:
    name = rels_name(part)
    return parse_rels(part, archive.read(name)) if name in archive.namelist() else []


def _type(name: str) -> str:
    return REL_BASE + name
