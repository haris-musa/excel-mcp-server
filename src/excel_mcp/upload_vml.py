"""Reading the links and form-control formulas of legacy (VML) drawings in uploads.

Excel reads VML as lenient HTML: attribute values need no quotes, any attribute named like
`href` or `src` can link or load a file, and form controls keep their cell links and macros
in elements. So the whole text is searched instead of parsed, and nothing is looked for only
inside what looks like a tag: broken tags cannot hide an attribute that way. An attribute inside
the quotes of another is refused, because the quotes may open in a comment or in other text.
"""

import html
import re
from collections.abc import Iterator

from excel_mcp.errors import InvalidArgumentError, UnsafeFormulaError

# An unquoted value runs to whitespace or ">" as in HTML, quote marks included, so a stray or
# unclosed quote cannot cut a value short.
_VALUE = r"""\s*=\s*(?:"([^"]*)"|'([^']*)'|([^ \t\n\r\f>]+))"""
_LINK_NAME = r"(?:[\w.-]+:)?[\w.-]*(?:href|src)"
LINK = re.compile(rf"(?<![\w.:-]){_LINK_NAME}{_VALUE}", re.IGNORECASE)
# Shapes and form controls in DrawingML name their macro and linked cells in these
# attributes; Excel never writes them in VML, but a lenient reader might still take them.
_CONTROL_NAME = r"(?:[\w.-]+:)?(macro|fmlaMacro|textlink|linkedCell|listFillRange)"
_CONTROL_ATTRIBUTE = re.compile(rf"(?<![\w.:-]){_CONTROL_NAME}{_VALUE}", re.IGNORECASE)
# Where an attribute can start in a tag. The "&src=" of a web address is not such a place.
_START = r"(?<=[\s\"'`/])"
_HAS_VALUE = r"\s*=\s*[^\s>]"
_LINK_START = re.compile(_START + _LINK_NAME + _HAS_VALUE, re.IGNORECASE)
_CONTROL_START = re.compile(_START + _CONTROL_NAME + _HAS_VALUE, re.IGNORECASE)
# A form-control formula element, its text, and the closing tag that must follow the text.
# Excel writes these elements without attributes; any other form is left over and refused.
_FORMULA = re.compile(
    r"<(?:[\w.-]+:)?(fmla\w*)\s*(/?)>([^<]*)(</(?:[\w.-]+:)?\1\s*>)?", re.IGNORECASE
)
# Any formula tag, however spaced: one left over after the elements are read hides its text.
_FORMULA_TAG = re.compile(r"<\s*/?\s*((?:[\w.-]+:)?fmla\w*)", re.IGNORECASE)


def decode(data: bytes, part: str) -> str:
    # Excel ignores a legacy drawing that is not single-byte text, so there is no reason to
    # accept one, and its links could not be searched.
    if b"\x00" in data:
        raise InvalidArgumentError(f"The uploaded workbook part {part} is not a text drawing.")
    return data.decode("utf-8", "ignore")


def links(text: str) -> Iterator[str]:
    """The target of each link."""
    for found in _attributes(text, LINK, _LINK_START):
        yield target(found)


def target(link: re.Match[str]) -> str:
    return html.unescape(_value(link))


def _value(found: re.Match[str]) -> str:
    return next(value for value in found.groups()[-3:] if value is not None)


def control_attributes(text: str) -> Iterator[tuple[str, str]]:
    """Each macro or cell-link attribute, by name and value."""
    for found in _attributes(text, _CONTROL_ATTRIBUTE, _CONTROL_START):
        yield found[1], html.unescape(_value(found)).strip()


def _attributes(
    text: str, attribute: re.Pattern[str], start: re.Pattern[str]
) -> Iterator[re.Match[str]]:
    """Each match of `attribute`; raises when the value of one covers the start of another."""
    starts = (match.start() for match in start.finditer(text))
    following = next(starts, None)
    for found in attribute.finditer(text):
        while following is not None and following < found.end():
            if following != found.start():
                raise UnsafeFormulaError(
                    "The workbook has a legacy drawing with a link or macro inside the value of "
                    "another attribute, so it cannot be checked and cannot be uploaded."
                )
            following = next(starts, None)
        yield found


def formulas(text: str) -> Iterator[tuple[str, str]]:
    """Each form-control formula element's name and text."""
    for found in _FORMULA.finditer(text):
        name, slash, value, end = found.groups()
        closed = slash == "/"
        # Text after a tag written as closed could still be read as the element's text.
        if (closed and (end is not None or value.strip())) or (not closed and end is None):
            _refuse(name)
        yield name, html.unescape(value).strip()
    if leftover := _FORMULA_TAG.search(_FORMULA.sub("", text)):
        _refuse(leftover[1])


def _refuse(name: str) -> None:
    raise UnsafeFormulaError(
        f"The workbook has a form control whose {name} is not plain text, so it cannot be "
        "checked and cannot be uploaded."
    )
