"""Attributes written ``name="value"``, the one form the text patterns over XML parts expect.

XML also allows ``name='value'`` and spaces around the ``=``. Excel never writes either, but
other programs do, and the server reads, edits and carries along much of a file as text. So a
part is put in Excel's form where it is read from the file, and everything after that can
rely on it.
"""

import re
from collections.abc import Iterator
from itertools import chain

# Where an unusual attribute could be. Two patterns that start with a literal search a large
# sheet several times faster than one that starts with a class.
_AFTER = re.compile(rb"=[\s']")
_BEFORE = re.compile(rb"[ \t\r\n]=")
# Comments and CDATA sections are skipped whole; a start tag's quoted values may hold ">".
_MARKUP = re.compile(
    rb"<!--.*?-->|<!\[CDATA\[.*?\]\]>"
    rb"""|<[^\s>/!?]+(?:\s+[^\s=>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*\s*/?>""",
    re.S,
)
_ATTRIBUTE = re.compile(rb"""(\s+[^\s=>/]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""")


def double_quoted(data: bytes) -> bytes:
    """``data`` with each attribute of its start tags written ``name="value"``."""
    if not any(_in_start_tag(data, position) for position in _candidates(data)):
        return data
    return _MARKUP.sub(_tag, data)


def _candidates(data: bytes) -> Iterator[int]:
    return (found.start() for found in chain(_AFTER.finditer(data), _BEFORE.finditer(data)))


def _in_start_tag(data: bytes, position: int) -> bool:
    """Whether ``position`` is inside a start tag rather than in text or the XML declaration.

    No attribute value or text holds a "<", so the markup around it starts at the last one.
    """
    markup = _MARKUP.match(data, data.rfind(b"<", 0, position))
    return markup is not None and markup.end() > position and not markup[0].startswith(b"<!")


def _tag(markup: re.Match[bytes]) -> bytes:
    if markup[0].startswith(b"<!"):
        return markup[0]
    return _ATTRIBUTE.sub(_attribute, markup[0])


def _attribute(found: re.Match[bytes]) -> bytes:
    value = found[2] if found[2] is not None else found[3].replace(b'"', b"&quot;")
    return found[1] + b'="' + value + b'"'
