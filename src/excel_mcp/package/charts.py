"""Charts as they are in the file.

openpyxl rebuilds a chart from the part of it that it has a model for. Labels taken from
cells, series hidden with the chart filter, text boxes and pictures drawn on the chart, the
rotation of 3-D charts, automatic titles and the chart's style are not in that model. No tool
changes a chart that is already in the workbook, only the references in it, so it is saved as
the XML it came with, with those references updated.
"""

import re
from collections.abc import Callable, Iterator
from xml.parsers import expat
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.chart._chart import ChartBase

from excel_mcp.package.model import Link, Part, cloned, workbook_sheets
from excel_mcp.package.patch import Edit, splice
from excel_mcp.package.reader import Reader
from excel_mcp.package.scan import start_tag
from excel_mcp.xml_text import attribute

_NAME = "excel_mcp_part_name"
_PART = "excel_mcp_part"
_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_CHART_2013 = "http://schemas.microsoft.com/office/drawing/2012/chart"
_CHART_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"
# <c:f> holds the references of what is drawn, <c15:sqref> those of filtered series.
_REFERENCES = frozenset({f"{_CHART} f", f"{_CHART_2013} f", f"{_CHART_2013} sqref"})
_SHAPE = f"{_CHART_DRAWING} sp"
CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
_SHAPES = "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"
# The cell whose text a shape drawn on the chart shows.
_TEXT_LINK = re.compile(rb'(?<=\stextlink=)"[^"]*"')


def set_part_name(chart: ChartBase, name: str) -> None:
    """Remember which part of the file `chart` was read from."""
    vars(chart)[_NAME] = name


def capture(reader: Reader, workbook: Workbook) -> None:
    """Keep the part of every chart that was read from the file, with what it refers to.

    The chart itself does not count towards what the reader may carry along: it is spreadsheet
    data, the values it draws, which openpyxl has loaded as well. Each further copy of it does,
    for another chart that was read from the same part, and so do further copies of the parts it
    refers to.
    """
    names: set[str] = set()
    for chart in _charts(workbook):
        name = vars(chart)[_NAME]
        data = reader.read(name) if name in names else reader.xml(name)
        names.add(name)
        vars(chart)[_PART] = Part(name, chart.mime_type, data, _own_links(reader, name, names))


def _own_links(reader: Reader, chart: str, names: set[str]) -> list[Link]:
    """The relationships of a chart, with parts that no other chart has."""
    links = cloned(reader.links(chart, lambda _: True))
    for link in links:
        if isinstance(link.target, Part):
            link.target.unique = True  # Excel refuses a file where two charts share a style
            if link.target.name in names:
                reader.read(link.target.name)  # counts the copy
            names.add(link.target.name)
    return links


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
    if part is not None:
        rewrite_part(part, rewrite)


def rewrite_part(part: Part, rewrite: Callable[[str], str]) -> None:
    """`rewrite_references` for the part itself, which is all there is of a chart in a group."""
    part.data = _rewritten(part.data, rewrite)
    for link in part.links:
        shapes = link.target
        if isinstance(shapes, Part) and shapes.content_type == _SHAPES:
            shapes.data = _rewritten(shapes.data, rewrite)


def _rewritten(data: bytes, rewrite: Callable[[str], str]) -> bytes:
    """The XML with its references updated and every other byte as it was."""
    parser = expat.ParserCreate(namespace_separator=" ")
    parser.buffer_text = True
    edits: list[Edit] = []
    text: list[str] = []
    opened = 0  # where the text of the reference being read starts

    def start(name: str, attributes: dict[str, str]) -> None:
        nonlocal opened
        if name in _REFERENCES:
            text.clear()
            opened = start_tag(data, parser.CurrentByteIndex).end()
            parser.CharacterDataHandler = text.append
        elif name == _SHAPE and (old := attributes.get("textlink")):
            new = rewrite(old)
            tag = start_tag(data, parser.CurrentByteIndex)
            link = _TEXT_LINK.search(data, *tag.span())
            if new != old and link:
                edits.append((*link.span(), attribute(new).encode()))

    def end(name: str) -> None:
        if name not in _REFERENCES:
            return
        parser.CharacterDataHandler = None
        old = "".join(text)
        new = rewrite(old) if old else old
        if new != old:
            edits.append((opened, parser.CurrentByteIndex, escape(new).encode()))

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.Parse(data, True)
    return splice(data, edits)


def _charts(workbook: Workbook) -> Iterator[ChartBase]:
    for sheet in workbook_sheets(workbook):
        yield from sheet._charts  # pyright: ignore[reportAttributeAccessIssue]
