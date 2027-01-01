"""Charts and pictures count towards the cells a workbook may load, each time they are repeated."""

import base64
import functools
import io
import re
import zipfile
from pathlib import Path

import pytest
from mcp import Client
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chartsheet import Chartsheet
from openpyxl.drawing.image import Image
from openpyxl.worksheet.worksheet import Worksheet
from PIL import Image as Picture

from excel_mcp.config import Limits
from tests.conftest import error_text, lazily, server_for
from tests.package_builders import wrap_chart

pytestmark = pytest.mark.anyio

DRAWING = "xl/drawings/drawing1.xml"
LIMIT = 1000
_ANCHOR = re.compile(r"<(?:xdr:)?(oneCellAnchor|absoluteAnchor)>.*</(?:xdr:)?\1>", re.S)
READ = ("read_range", {"range": "A1"})
DESCRIBE = ("describe_sheet", {})
WRITE = ("write_range", {"at": "A1", "rows": [[1]]})
EVALUATE = ("trace_formula", {"range": "B1", "direction": "evaluate"})


def _chart(sheet: Worksheet) -> BarChart:
    chart = BarChart()
    chart.add_data(Reference(sheet, min_col=1, min_row=1, max_row=2))
    return chart


def _picture() -> Image:
    buffer = io.BytesIO()
    Picture.effect_noise((64, 64), 90).save(buffer, "PNG")
    return Image(buffer)


@functools.lru_cache(maxsize=16)
def _workbook(kind: str, repeats: int) -> bytes:
    """A workbook whose one drawing shows its one chart or picture ``repeats`` times."""
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet["A1"], sheet["B1"] = 1, "=A1+1"
    if kind == "picture":
        sheet.add_image(_picture(), "D2")
    elif kind in ("chart", "wrapped chart"):
        sheet.add_chart(_chart(sheet), "D2")
    else:
        chartsheet: Chartsheet = workbook.create_chartsheet("Chart")
        chartsheet.add_chart(_chart(sheet))
    saved, repeated = io.BytesIO(), io.BytesIO()
    workbook.save(saved)
    with zipfile.ZipFile(saved) as source, zipfile.ZipFile(repeated, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            if name == DRAWING:
                if kind == "wrapped chart":
                    data = wrap_chart(data)
                text, count = _ANCHOR.subn(lambda found: found[0] * repeats, data.decode())
                assert count == 1
                data = text.encode()
            target.writestr(name, data)
    return repeated.getvalue()


async def _call(files: Path, tool: str, **arguments: object) -> tuple[bool, str]:
    server = server_for([files], limits=Limits(max_loaded_cells=LIMIT))
    async with Client(server) as client:
        result = await client.call_tool(tool, arguments)
    return result.is_error, error_text(result)


@pytest.mark.parametrize("lazy", [False, True], ids=["whole", "lazy"])
@pytest.mark.parametrize(
    ("kind", "tool"),
    [
        ("chart", DESCRIBE),
        ("chart", WRITE),
        ("wrapped chart", WRITE),
        ("chart", EVALUATE),
        ("picture", DESCRIBE),
        ("picture", WRITE),
        ("chart sheet", DESCRIBE),
        ("chart sheet", READ),
    ],
)
async def test_a_drawing_that_repeats_its_content_is_refused(
    files: Path,
    monkeypatch: pytest.MonkeyPatch,
    kind: str,
    tool: tuple[str, dict[str, object]],
    lazy: bool,
) -> None:
    name, arguments = tool
    book = {"path": "book.xlsx", "sheet": "Data", **arguments}
    path = files / "book.xlsx"

    async def opened(repeats: int) -> tuple[bool, str]:
        path.write_bytes(_workbook(kind, repeats))
        if not lazy:
            return await _call(files, name, **book)
        with lazily(monkeypatch):
            return await _call(files, name, **book)

    failed, message = await opened(3)
    assert not failed, message
    failed, message = await opened(300)
    assert failed
    assert "charts and pictures counted as cells" in message
    assert "--max-loaded-cells" in message


async def test_an_upload_with_a_repeated_chart_sheet_is_refused(files: Path) -> None:
    content = base64.b64encode(_workbook("chart sheet", 300)).decode()
    failed, message = await _call(files, "import_workbook", path="new.xlsx", content_base64=content)
    assert failed
    assert "charts and pictures counted as cells" in message
    assert not (files / "new.xlsx").exists()
