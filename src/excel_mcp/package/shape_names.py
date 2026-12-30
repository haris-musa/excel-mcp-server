"""The names of charts and other shapes.

openpyxl forgets the name Excel gave a chart ("Chart 1") when it reads a drawing. The package
layer reads the names from the file and keeps them on the charts openpyxl made, so that they
are written back and tools can select a chart by its name.
"""

import re
from html import escape, unescape

from openpyxl.chart._chart import ChartBase

_KEY = "excel_mcp_name"
_SHAPE_NAME = re.compile(r"<(?:\w+:)?cNvPr\b[^>]*?\bname=\"([^\"]*)\"")


def name_of(shape: ChartBase) -> str | None:
    return vars(shape).get(_KEY)


def set_name(shape: ChartBase, name: str) -> None:
    vars(shape)[_KEY] = name


def anchored_name(xml: str) -> str | None:
    """The name of the first shape of an anchor's XML."""
    found = _SHAPE_NAME.search(xml)
    return unescape(found[1]) if found and found[1] else None


def renamed(xml: str, name: str) -> str:
    """An anchor's XML with another name for its first shape."""
    found = _SHAPE_NAME.search(xml)
    return xml[: found.start(1)] + escape(name) + xml[found.end(1) :] if found else xml


def restore_names(shapes: list[ChartBase], names: list[str | None]) -> None:
    """Name `shapes` by `names`, which come in the order openpyxl lists them, if there are as
    many names as shapes."""
    if len(shapes) == len(names):
        for shape, name in zip(shapes, names, strict=True):
            if name:
                set_name(shape, name)
