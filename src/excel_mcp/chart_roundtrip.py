"""Correct what openpyxl forgets or garbles when it reads and writes charts.

openpyxl forgets which part of the file a chart came from, which is what the package layer
saves instead of openpyxl's version of the chart (`package.charts`). It also gives every text
paragraph an empty run, which reads as the text "None". Its data label number formats are
written without ``sourceLinked="0"``, which Excel reads as "use the cell's format". It writes
every chart as "Chart <n>", so charts are written with the names they have instead.
"""

# pyright: reportArgumentType=false, reportAttributeAccessIssue=false, reportOptionalMemberAccess=false
# openpyxl's stubs type its enum-like fields as Literals and its descriptors as plain attributes.
# ruff: noqa: N803  (the argument names are openpyxl's)

from functools import partialmethod

from openpyxl.chart import reader
from openpyxl.chart._chart import ChartBase
from openpyxl.chart.chartspace import ChartSpace
from openpyxl.chart.label import DataLabel, DataLabelList
from openpyxl.descriptors import Descriptor
from openpyxl.drawing import effect, geometry, text
from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
from openpyxl.reader import drawings
from openpyxl.xml.constants import CHART_NS, DRAWING_NS, SHEET_DRAWING_NS
from openpyxl.xml.functions import Element

from excel_mcp.package.charts import set_part_name
from excel_mcp.package.scan import MC_NS
from excel_mcp.package.shape_names import name_of

# openpyxl gives up a chart, or the whole drawing of a picture, that lacks one of the attributes
# Excel leaves out at their defaults, here with the defaults of the DrawingML schema ...
_SCHEMA_DEFAULTS = {
    geometry.Bevel: {"w": 76200, "h": 76200},
    effect.AlphaModulateFixedEffect: {"amt": 100_000},
    effect.BlurEffect: {"rad": 0},
    effect.GlowEffect: {"rad": 0},
    effect.HSLEffect: {"hue": 0, "sat": 0, "lum": 0},
    effect.InnerShadowEffect: {"blurRad": 0, "dist": 0, "dir": 0},
    effect.OuterShadow: {"algn": "b"},
    effect.PresetShadowEffect: {"dist": 0, "dir": 0},
    effect.ReflectionEffect: {
        **dict.fromkeys(("blurRad", "stPos", "endA", "dist", "dir", "kx", "ky"), 0),
        **dict.fromkeys(("stA", "endPos", "sx", "sy"), 100_000),
        "fadeDir": 5_400_000,
        "algn": "b",
    },
}
# ... or that has one of these, whose type in openpyxl is one that no value can have.
_MISTYPED = {
    geometry.Camera: ["zoom"],
    geometry.Shape3D: ["z"],
    text.PresetTextShape: ["prst"],
    text.TabStop: ["pos", "algn"],
}
_FRAME = f"{{{SHEET_DRAWING_NS}}}graphicFrame"
_PICTURE = f"{{{SHEET_DRAWING_NS}}}pic"
_ALTERNATE = f"{{{MC_NS}}}AlternateContent"
_GRAPHIC = f"{{{DRAWING_NS}}}graphic"
_CHART = f"{{{DRAWING_NS}}}graphicData[@uri='{CHART_NS}']/{{{CHART_NS}}}chart"
_inits = {kind: kind.__init__ for kind in _SCHEMA_DEFAULTS}
_read_drawing = SpreadsheetDrawing.from_tree
_get_rel = drawings.get_rel
_read_chart = reader.read_chart
_init_paragraph = text.Paragraph.__init__
_labels_to_tree = DataLabelList.to_tree
_label_to_tree = DataLabel.to_tree
_write_drawing = SpreadsheetDrawing._write
_chart_frame = SpreadsheetDrawing._chart_frame


def _read_charts_and_pictures(tree):
    """Read a drawing without its other shapes, which the package layer keeps. openpyxl drops
    them, but one it cannot read, such as a text box with tab stops, cost the sheet its charts."""
    modeled = []
    for anchor in tree:
        frame = anchor.find(_FRAME)
        if frame is not None:
            # openpyxl needs the graphic directly in the frame. Read only one copy even
            # when both the choice and the fallback show the chart.
            for graphic in frame.iterfind(f"{_ALTERNATE}/{{{MC_NS}}}*/{_GRAPHIC}"):
                if graphic.find(_CHART) is not None:
                    frame.append(graphic)
                    break
        if frame is not None or anchor.find(_PICTURE) is not None:
            modeled.append(anchor)
    tree[:] = modeled
    return _read_drawing(tree)


def _get_chart_part(archive, deps, id=None, cls=None):
    chartspace = _get_rel(archive, deps, id, cls)
    chartspace.part_name = deps.get(id).target
    return chartspace


def _read_chart_with_part(chartspace: ChartSpace) -> ChartBase:
    chart = _read_chart(chartspace)
    set_part_name(chart, chartspace.part_name)
    return chart


def _paragraph_without_empty_run(self, pPr=None, endParaRPr=None, r=None, br=None, fld=None):
    _init_paragraph(self, pPr, endParaRPr, [] if r is None else r, br, fld)


def _unlink_number_format(tree: Element) -> Element:
    for node in tree.iter("numFmt"):
        node.set("sourceLinked", "0")
    return tree


def _labels_with_own_format(self, *args, **kw):
    return _unlink_number_format(_labels_to_tree(self, *args, **kw))


def _label_with_own_format(self, *args, **kw):
    return _unlink_number_format(_label_to_tree(self, *args, **kw))


def _write_named_drawing(self):
    self.shape_names = [name_of(shape) for shape in self.charts]
    return _write_drawing(self)


def _named_chart_frame(self, idx):
    frame = _chart_frame(self, idx)
    frame.nvGraphicFramePr.cNvPr.name = (
        self.shape_names[idx - 1] or frame.nvGraphicFramePr.cNvPr.name
    )
    return frame


def install() -> None:
    """Replace the functions of openpyxl. Safe to call again."""
    for kind, defaults in _SCHEMA_DEFAULTS.items():
        kind.__init__ = partialmethod(_inits[kind], **defaults)
    for kind, names in _MISTYPED.items():
        for name in names:
            setattr(kind, name, Descriptor(name))
    SpreadsheetDrawing.from_tree = _read_charts_and_pictures
    drawings.get_rel = _get_chart_part
    drawings.read_chart = _read_chart_with_part
    text.Paragraph.__init__ = _paragraph_without_empty_run
    DataLabelList.to_tree = _labels_with_own_format
    DataLabel.to_tree = _label_with_own_format
    SpreadsheetDrawing._write = _write_named_drawing
    SpreadsheetDrawing._chart_frame = _named_chart_frame
