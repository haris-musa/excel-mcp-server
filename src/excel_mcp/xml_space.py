"""Writing text that is only whitespace so that Excel keeps it.

openpyxl marks text `xml:space="preserve"` only when it has other characters too. Excel drops
whitespace that is not marked, so a cell holding only spaces is read back as empty text, and a
rich-text run of only spaces is emptied, which makes Excel refuse the whole file.
"""

from typing import Any

import openpyxl.cell._writer as cell_writer
import openpyxl.cell.rich_text as rich_text
import openpyxl.descriptors.nested as nested
from openpyxl.xml.constants import XML_NS

_SPACE = f"{{{XML_NS}}}space"


def keeps_whitespace(text: str) -> bool:
    """Whether text must be marked so that Excel keeps its leading or trailing whitespace."""
    return text != text.strip()


def _whitespace(node: Any) -> None:
    if node.text and keeps_whitespace(node.text):
        node.set(_SPACE, "preserve")


def install() -> None:
    """Make openpyxl mark all text it writes that Excel would trim. Safe to call again."""
    for module in (cell_writer, rich_text, nested):
        module.whitespace = _whitespace  # pyright: ignore[reportAttributeAccessIssue]
