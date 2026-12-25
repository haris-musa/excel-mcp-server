"""Builds small .xlsb workbooks record by record, as [MS-XLSB] describes them.

Real files come from Excel (`fixtures/excel_binary.xlsb`); these are for what Excel does not
write: damaged records, odd orders and forced values.
"""

import struct
import zipfile
from pathlib import Path
from xml.sax.saxutils import quoteattr

DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/"
MAIN_TYPE = "application/vnd.ms-excel.sheet.binary.macroEnabled.main"
GENERAL, DATE, ELAPSED, PERCENT = range(4)
"""The cell formats of every built workbook, by index."""


def record(kind: int, data: bytes = b"") -> bytes:
    head = bytes([kind]) if kind < 0x80 else bytes([kind & 0x7F | 0x80, kind >> 7])
    size = len(data)
    while size > 0x7F:
        head += bytes([size & 0x7F | 0x80])
        size >>= 7
    return head + bytes([size]) + data


def text(value: str) -> bytes:
    encoded = value.encode("utf-16-le")
    return struct.pack("<I", len(encoded) // 2) + encoded


def row(number: int, *cells: bytes) -> bytes:
    """A 1-based row followed by its cells."""
    header = struct.pack("<IIHHBI", number - 1, 0, 300, 0, 0, 0)
    return record(0, header) + b"".join(cells)


def cell(kind: int, column: int, value: bytes = b"", style: int = GENERAL) -> bytes:
    """A cell in a 1-based column."""
    return record(kind, struct.pack("<II", column - 1, style) + value)


def short(kind: int, value: bytes = b"", style: int = GENERAL) -> bytes:
    """A cell without its column (records 12 to 18), as SheetJS writes all but a row's first."""
    return record(kind, struct.pack("<I", style) + value)


def number(column: int, value: float, style: int = GENERAL) -> bytes:
    return cell(5, column, struct.pack("<d", value), style)


def shared(column: int, index: int) -> bytes:
    return cell(7, column, struct.pack("<I", index))


def formula(kind: int, column: int, result: bytes, style: int = GENERAL) -> bytes:
    """A formula cell with its saved result; the formula itself is ``=1``."""
    return cell(kind, column, result + struct.pack("<HIBHI", 0, 3, 0x1E, 1, 0), style)


def sheet(*rows: bytes) -> bytes:
    body = record(145) + b"".join(rows) + record(146)
    return record(129) + body + record(130)


def styles(custom: str = "[h]:mm") -> bytes:
    """The styles part; ``custom`` is the number format of ELAPSED."""
    formats = struct.pack("<H", 164) + text(custom)
    font = struct.pack("<HHHHBBBB8sB", 220, 0, 400, 0, 0, 2, 0, 0, b"\x07\x01" + b"\0" * 6, 2)
    fill = struct.pack("<I8s8sI", 0, b"\x03\x40\0\0\0\0\0\xff", b"\x03\x41\0\0\xff\xff\xff\xff", 0)
    fill += struct.pack("<5dI", 0, 0, 0, 0, 0, 0)
    border = b"\0" + (b"\0\0" + b"\x01" + b"\0" * 7) * 5
    return b"".join(
        [
            record(278),
            record(615, struct.pack("<I", 1)) + record(44, formats) + record(616),
            record(611, struct.pack("<I", 1)) + record(43, font + text("Calibri")) + record(612),
            record(603, struct.pack("<I", 2)) + record(45, fill) * 2 + record(604),
            record(613, struct.pack("<I", 1)) + record(46, border) + record(614),
            record(626, struct.pack("<I", 1)) + _format(0xFFFF, 0) + record(627),
            record(617, struct.pack("<I", 4)),
            *(_format(0, number_format) for number_format in (0, 14, 164, 9)),
            record(618),
            record(619, struct.pack("<I", 1)),
            record(48, struct.pack("<IHBB", 0, 1, 0, 0) + text("Normal")),
            record(620),
            record(279),
        ]
    )


def _format(parent: int, number_format: int) -> bytes:
    return record(47, struct.pack("<HHHHHBBHBB", parent, number_format, 0, 0, 0, 0, 0, 16, 0, 0))


def strings(*items: bytes) -> bytes:
    count = struct.pack("<II", len(items), len(items))
    return record(159, count) + b"".join(record(19, item) for item in items) + record(160)


def plain(value: str) -> bytes:
    return b"\0" + text(value)


def workbook(names: list[str], *, date_1904: bool = False, states: tuple[int, ...] = ()) -> bytes:
    bundle = b"".join(
        record(
            156,
            struct.pack("<II", states[index] if states else 0, index + 1)
            + text(f"rId{index + 1}")
            + text(name),
        )
        for index, name in enumerate(names)
    )
    view = struct.pack("<iiIIIIIB", 0, 0, 20000, 10000, 600, 0, 0, 0x78)
    return b"".join(
        [
            record(131),
            record(153, struct.pack("<II", date_1904, 0) + text("")),
            record(135) + record(158, view) + record(136),
            record(143) + bundle + record(144),
            record(132),
        ]
    )


def write_xlsb(path: Path, sheets: dict[str, bytes], **parts: bytes) -> Path:
    """Write a workbook of ``sheets`` by name. ``parts`` replaces ``workbook``, ``styles`` or
    ``strings`` (the shared strings) with other content."""
    count = len(sheets)
    content = {f"xl/worksheets/sheet{i}.bin": data for i, data in enumerate(sheets.values(), 1)}
    kinds = [("worksheet", f"worksheets/sheet{i}.bin") for i in range(1, count + 1)]
    kinds += [("styles", "styles.bin"), ("sharedStrings", "sharedStrings.bin")]
    content["xl/workbook.bin"] = parts.get("workbook", workbook(list(sheets)))
    content["xl/styles.bin"] = parts.get("styles", styles())
    content["xl/sharedStrings.bin"] = parts.get("strings", strings())
    types = {f"xl/{target}": kind for kind, target in [("workbook", "workbook.bin"), *kinds]}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", _content_types(types))
        archive.writestr("_rels/.rels", _rels([("officeDocument", "xl/workbook.bin")]))
        archive.writestr("xl/_rels/workbook.bin.rels", _rels(kinds))
        for name, data in content.items():
            archive.writestr(name, data)
    return path


def _rels(targets: list[tuple[str, str]]) -> str:
    items = "".join(
        f'<Relationship Id="rId{index}" Type="{OFFICE_RELS}{kind}" Target={quoteattr(target)}/>'
        for index, (kind, target) in enumerate(targets, 1)
    )
    return f'{DECLARATION}<Relationships xmlns="{PACKAGE}relationships">{items}</Relationships>'


def _content_types(kinds: dict[str, str]) -> str:
    items = "".join(
        f'<Override PartName="/{name}" ContentType="'
        + (MAIN_TYPE if kind == "workbook" else f"application/vnd.ms-excel.{kind}")
        + '"/>'
        for name, kind in kinds.items()
    )
    rels = "application/vnd.openxmlformats-package.relationships+xml"
    default = f'<Default Extension="rels" ContentType="{rels}"/>'
    return f'{DECLARATION}<Types xmlns="{PACKAGE}content-types">{default}{items}</Types>'
