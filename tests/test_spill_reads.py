"""Reading spilled values of an uncached dynamic array formula outside its anchor."""

from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio


@pytest.fixture
def spill(files: Path) -> Path:
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Metrics"
    ws["A1"] = ArrayFormula(ref="A1", text="=_xlfn.SEQUENCE(4)")
    wb.save(files / "spill.xlsx")
    return files


async def test_a_spill_reads_the_same_from_a_subrange_or_a_later_page(
    call: ToolCall, spill: Path
) -> None:
    book = {"path": "spill.xlsx", "sheet": "Metrics", "mode": "values"}
    whole = await call("read_range", **book, range="A1:A4")
    assert whole["values"] == [[1], [2], [3], [4]]

    subrange = await call("read_range", **book, range="A2:A4")
    assert subrange["values"] == [[2], [3], [4]]

    first = await call("read_range", **book, range="A1:A4", max_cells=2)
    assert first["values"] == [[1], [2]]
    assert first["next_range"] == "A3:A4"
    second = await call("read_range", **book, range=first["next_range"], max_cells=2)
    assert second["values"] == [[3], [4]]
