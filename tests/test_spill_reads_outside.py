"""Spills from anchors outside the page, and what they must leave alone."""

from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio


async def read(
    call: ToolCall, files: Path, formula: str, ref: str, cells: dict[str, str | int] | None = None
) -> dict[str, Any]:
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Metrics"
    ws["A1"] = ArrayFormula(ref="A1", text=formula)
    for name, value in (cells or {}).items():
        ws[name] = value
    wb.save(files / "spill.xlsx")
    return await call("read_range", path="spill.xlsx", sheet="Metrics", mode="values", range=ref)


async def test_a_spill_from_the_left_reaches_the_page(call: ToolCall, files: Path) -> None:
    result = await read(call, files, "=_xlfn.SEQUENCE(2,3)", "B2:C2")

    assert result["values"] == [[5, 6]]


async def test_a_blocked_spill_outside_the_page_leaves_it_alone(
    call: ToolCall, files: Path
) -> None:
    result = await read(call, files, "=_xlfn.SEQUENCE(4)", "A2:A4", {"A3": "x"})

    assert result["values"] == [[], ["x"]]


async def test_an_uncalculable_formula_outside_the_page_is_not_reported(
    call: ToolCall, files: Path
) -> None:
    result = await read(call, files, "=_xlfn.NOSUCHFUNCTION()", "A2:A3", {"A3": 1})

    assert result["values"] == [[], [1]]
    assert not result.get("uncalculated")


async def test_a_self_referring_spill_outside_the_page_does_not_fail_the_read(
    call: ToolCall, files: Path
) -> None:
    result = await read(call, files, "=_xlfn.ANCHORARRAY(A1)", "B1:B2", {"B2": 1})

    assert result["values"] == [[], [1]]
    assert not result.get("uncalculated")
