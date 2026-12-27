"""Charts as they are in the file.

openpyxl rebuilds a chart from the part of it that it has a model for. Labels taken from
cells, series hidden with the chart filter, text boxes and pictures drawn on the chart, the
rotation of 3-D charts, automatic titles and the chart's style are not in that model. No tool
changes a chart that is already in the workbook, only the references in it, so it is saved as
the XML it came with, with those references updated.
"""

import re
from collections.abc import Callable, Iterator
from html import unescape
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.chart._chart import ChartBase

from excel_mcp.package.model import Part, workbook_sheets
from excel_mcp.package.reader import Reader

_NAME = "excel_mcp_part_name"
_PART = "excel_mcp_part"
# <c:f> holds the references of what is drawn, <c15:sqref> those of filtered series.
_REFERENCE = re.compile(r"(<(?:[\w.-]+:)?(f|sqref)\b[^>]*>)([^<]+)(</(?:[\w.-]+:)?\2>)")
_SHAPES = "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"
# The cell whose text a shape drawn on the chart shows.
_TEXT_LINK = re.compile(r'(\btextlink=")([^"]+)(")')


def set_part_name(chart: ChartBase, name: str) -> None:
    """Remember which part of the file `chart` was read from."""
    vars(chart)[_NAME] = name


def capture(reader: Reader, workbook: Workbook) -> None:
    """Keep the part of every chart that was read from the file, with what it refers to.

    The chart itself does not count towards what the reader may carry along: it is spreadsheet
    data, the values it draws, which openpyxl has loaded as well. Each further copy of it does,
    for another chart that was read from the same part.
    """
    names: set[str] = set()
    for chart in _charts(workbook):
        name = vars(chart)[_NAME]
        data = reader.read(name) if name in names else reader.xml(name)
        names.add(name)
        links = reader.links(name, lambda _: True)
        for link in links:
            if isinstance(link.target, Part):
                link.target.unique = True  # Excel refuses a file where two charts share a style
        vars(chart)[_PART] = Part(name, chart.mime_type, data, links)


def kept(workbook: Workbook) -> list[tuple[str, Part]]:
    """The charts that came with the file, as (part openpyxl wrote the chart to, its own part)."""
    return [
        (chart.path.lstrip("/"), vars(chart)[_PART])
        for chart in _charts(workbook)
        if _PART in vars(chart)
    ]


def rewrite_references(chart: ChartBase, rewrite: Callable[[str], str]) -> None:
    """Update the references in the part of a chart and in the shapes drawn on it; a chart made
    by a tool has no part."""
    part: Part | None = vars(chart).get(_PART)
    if part is None:
        return

    def reference(match: re.Match[str]) -> str:
        return f"{match[1]}{escape(rewrite(unescape(match[3])))}{match[4]}"

    def text_link(match: re.Match[str]) -> str:
        return f"{match[1]}{escape(rewrite(unescape(match[2])), {chr(34): '&quot;'})}{match[3]}"

    part.data = _REFERENCE.sub(reference, part.data.decode("utf-8")).encode("utf-8")
    for link in part.links:
        shapes = link.target
        if isinstance(shapes, Part) and shapes.content_type == _SHAPES:
            shapes.data = _TEXT_LINK.sub(text_link, shapes.data.decode("utf-8")).encode("utf-8")


def _charts(workbook: Workbook) -> Iterator[ChartBase]:
    for sheet in workbook_sheets(workbook):
        yield from sheet._charts  # pyright: ignore[reportAttributeAccessIssue]
