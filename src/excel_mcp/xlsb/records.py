"""The records that the parts of an .xlsb workbook consist of ([MS-XLSB] 2.1.4)."""

import struct
from collections.abc import Iterator
from typing import IO, Any

_CHUNK = 1 << 20
# A record starts with at most two bytes of type and four of size.
_MAX_HEADER = 6
_CONTINUES = 0x80
_LOW_BITS = 0x7F
_NULL_TEXT = 0xFFFFFFFF


class DamagedError(Exception):
    """A part does not follow the file format."""


class Fields:
    """Reads the fields of one record in order; reading past its end is an error."""

    def __init__(self, data: bytes, offset: int = 0) -> None:
        self._data = data
        self._offset = offset

    def skip(self, size: int) -> None:
        self._offset += size

    def uint8(self) -> int:
        return self._unpack("<B")

    def uint16(self) -> int:
        return self._unpack("<H")

    def uint32(self) -> int:
        return self._unpack("<I")

    def double(self) -> float:
        return self._unpack("<d")

    def text(self) -> str:
        """An XLWideString: a count of UTF-16 code units and the units."""
        start = self._offset + 4
        end = start + 2 * self.uint32()
        if end > len(self._data):
            raise DamagedError("a text is longer than its record")
        self._offset = end
        # Excel allows half a surrogate pair in a cell; JSON and UTF-8 do not.
        return self._data[start:end].decode("utf-16-le", errors="replace")

    def nullable_text(self) -> str | None:
        if self.uint32() == _NULL_TEXT:
            return None
        self._offset -= 4
        return self.text()

    def _unpack(self, layout: str) -> Any:
        try:
            (value,) = struct.unpack_from(layout, self._data, self._offset)
        except struct.error:
            raise DamagedError("a record is shorter than its fields") from None
        self._offset += struct.calcsize(layout)
        return value


def read_records(source: IO[bytes]) -> Iterator[tuple[int, bytes]]:
    """The type and data of each record, reading the part a block at a time."""
    buffer, offset, ended = b"", 0, False
    while True:
        if not ended and len(buffer) - offset < _MAX_HEADER:
            chunk = source.read(_CHUNK)
            ended = not chunk
            buffer, offset = buffer[offset:] + chunk, 0
            continue
        if offset == len(buffer):
            return
        kind, size, start = _header(buffer, offset)
        end = start + size
        if end > len(buffer):
            # Decompressing stops at the end of the part, whatever size the record claims.
            buffer, start, end = buffer[start:] + source.read(end - len(buffer)), 0, size
            if end > len(buffer):
                raise DamagedError("a record is cut off")
        yield kind, buffer[start:end]
        offset = end


def _header(buffer: bytes, offset: int) -> tuple[int, int, int]:
    """The type and size of the record at ``offset``, and where its data starts."""
    try:
        kind = buffer[offset]
        offset += 1
        if kind & _CONTINUES:
            kind = kind & _LOW_BITS | (buffer[offset] & _LOW_BITS) << 7
            offset += 1
        size = 0
        for shift in (0, 7, 14, 21):
            byte = buffer[offset]
            offset += 1
            size |= (byte & _LOW_BITS) << shift
            if not byte & _CONTINUES:
                break
    except IndexError:
        raise DamagedError("a record is cut off") from None
    return kind, size, offset
