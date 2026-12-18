"""Reading the links and form-control formulas of legacy (VML) drawings in uploads.

Excel reads VML as lenient HTML: attribute values need no quotes, any attribute named like
`href` or `src` can link or load a file, and form controls keep their cell links and macros
in elements. So the text is searched instead of parsed, which a broken tag cannot get around.
"""

import html
import re
from collections.abc import Iterator

from excel_mcp.errors import InvalidArgumentError, UnsafeFormulaError

LINK = re.compile(
    r"""(?<![\w.:-])(?:[\w.-]+:)?[\w.-]*(?:href|src)\s*=\s*"""
    r"""(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))""",
    re.IGNORECASE,
)
# A form-control formula element, its text, and the closing tag that must follow the text.
_FORMULA = re.compile(
    r"<(?:[\w.-]+:)?(fmla\w*)\b[^>]*?(/?)>([^<]*)(</(?:[\w.-]+:)?\1\s*>)?", re.IGNORECASE
)


def decode(data: bytes, part: str) -> str:
    # Excel ignores a legacy drawing that is not single-byte text, so there is no reason to
    # accept one, and its links could not be searched.
    if b"\x00" in data:
        raise InvalidArgumentError(f"The uploaded workbook part {part} is not a text drawing.")
    return data.decode("utf-8", "ignore")


def target(link: re.Match[str]) -> str:
    return html.unescape(next(value for value in link.groups() if value is not None))


def formulas(text: str) -> Iterator[tuple[str, str]]:
    """Each form-control formula element's name and text."""
    for found in _FORMULA.finditer(text):
        name, closed, value, end = found.groups()
        if not closed and end is None:
            raise UnsafeFormulaError(
                f"The workbook has a form control whose {name} is not plain text, so it "
                "cannot be checked and cannot be uploaded."
            )
        yield name, html.unescape(value).strip()
