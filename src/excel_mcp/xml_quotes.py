"""Attributes written ``name="value"``, the one form the text patterns over XML parts expect.

XML also allows ``name='value'`` and spaces around the ``=``. Excel never writes either, but
other programs do, and the server reads, edits and carries along much of a file as text. So a
part is put in Excel's form where it is read from the file, and everything after that can
rely on it.
"""

import re
from typing import overload

# Where an unusual attribute could be. Two patterns that start with a literal search a large
# sheet several times faster than one that starts with a class.
_AFTER = re.compile(rb"=[\s']")
_BEFORE = re.compile(rb"[ \t\r\n]=")
_AFTER_NEEDLES = (b"='", b"= ", b"=\t", b"=\n", b"=\r", b"=\x0b", b"=\x0c")
_BEFORE_NEEDLES = (b" =", b"\t=", b"\n=", b"\r=")
# A start tag's quoted values may hold ">", but nothing in it may hold "<".
_START_TAG = re.compile(rb"""<[^\s<>/!?]+(?:\s+[^\s=<>/]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*\s*/?>""")
# Comments and CDATA sections are skipped whole, to the end of the part if they are not closed.
_MARKUP = re.compile(rb"<!--.*?(?:-->|\Z)|<!\[CDATA\[.*?(?:\]\]>|\Z)|" + _START_TAG.pattern, re.S)
_ATTRIBUTE = re.compile(rb"""(?<!\s)(\s+[^\s=>/]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""")


@overload
def double_quoted(data: bytes) -> bytes: ...


@overload
def double_quoted(data: bytes | bytearray) -> bytes | bytearray: ...


def double_quoted(data: bytes | bytearray) -> bytes | bytearray:
    """``data`` with each attribute of its start tags written ``name="value"``."""
    has_after = any(needle in data for needle in _AFTER_NEEDLES) and _in_start_tag(data, _AFTER)
    has_before = (
        not has_after
        and any(needle in data for needle in _BEFORE_NEEDLES)
        and _in_start_tag(data, _BEFORE)
    )
    if not (has_after or has_before):
        return data
    return _MARKUP.sub(_tag, data)


def _in_start_tag(data: bytes | bytearray, pattern: re.Pattern[bytes]) -> bool:
    """Whether ``pattern`` is found in a start tag rather than in text or the XML declaration.

    The markup around a place starts at the last "<" before it. Each part of the data is
    searched for one once, however many places there are.
    """
    searched = tag_end = 0
    for found in pattern.finditer(data):
        opening = data.rfind(b"<", searched, found.start())
        searched = found.start()
        if opening >= 0:
            tag = _START_TAG.match(data, opening)
            tag_end = tag.end() if tag else 0
        if searched < tag_end:
            return True
    return False


def _tag(markup: re.Match[bytes]) -> bytes:
    if markup[0].startswith(b"<!"):
        return markup[0]
    return _ATTRIBUTE.sub(_attribute, markup[0])


def _attribute(found: re.Match[bytes]) -> bytes:
    value = found[2] if found[2] is not None else found[3].replace(b'"', b"&quot;")
    return found[1] + b'="' + value + b'"'
