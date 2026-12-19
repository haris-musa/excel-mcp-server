"""Reading the links and form-control formulas of legacy (VML) drawings in uploads.

Excel reads VML as lenient HTML: attribute values need no quotes, any attribute named like
`href` or `src` can link or load a file, and form controls keep their cell links and macros
in elements. So the text is searched instead of parsed, which a broken tag cannot get around.
"""

import html
import re
from collections.abc import Iterator

from excel_mcp.errors import InvalidArgumentError, UnsafeFormulaError

_VALUE = r"""\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))"""
LINK = re.compile(rf"(?<![\w.:-])(?:[\w.-]+:)?[\w.-]*(?:href|src){_VALUE}", re.IGNORECASE)
# Shapes and form controls in DrawingML name their macro and linked cells in these
# attributes; Excel never writes them in VML, but a lenient reader might still take them.
_CONTROL_ATTRIBUTE = re.compile(
    rf"(?<![\w.:-])(?:[\w.-]+:)?(macro|fmlaMacro|textlink|linkedCell|listFillRange){_VALUE}",
    re.IGNORECASE,
)
_TAG = re.compile(r"<[^>]*>")
# A form-control formula element, its text, and the closing tag that must follow the text.
_FORMULA = re.compile(
    r"<(?:[\w.-]+:)?(fmla\w*)\b([^>]*)>([^<]*)(</(?:[\w.-]+:)?\1\s*>)?", re.IGNORECASE
)
# Any formula tag, however spaced: one left over after the elements are read hides its text.
_FORMULA_TAG = re.compile(r"<\s*/?\s*((?:[\w.-]+:)?fmla\w*)", re.IGNORECASE)


def decode(data: bytes, part: str) -> str:
    # Excel ignores a legacy drawing that is not single-byte text, so there is no reason to
    # accept one, and its links could not be searched.
    if b"\x00" in data:
        raise InvalidArgumentError(f"The uploaded workbook part {part} is not a text drawing.")
    return data.decode("utf-8", "ignore")


def target(link: re.Match[str]) -> str:
    return html.unescape(_value(link))


def _value(found: re.Match[str]) -> str:
    return next(value for value in found.groups()[-3:] if value is not None)


def control_attributes(text: str) -> Iterator[tuple[str, str]]:
    """Each macro or cell-link attribute in a tag, by name and value."""
    for tag in _TAG.finditer(text):
        for found in _CONTROL_ATTRIBUTE.finditer(tag[0]):
            yield found[1], html.unescape(_value(found)).strip()


def formulas(text: str) -> Iterator[tuple[str, str]]:
    """Each form-control formula element's name and text."""
    for found in _FORMULA.finditer(text):
        name, attributes, value, end = found.groups()
        closed = attributes.rstrip().endswith("/")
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
