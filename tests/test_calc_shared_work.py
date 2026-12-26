"""One call has one limit on the calculator's work, however many formulas or steps it covers."""

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_mcp.calc import engine
from excel_mcp.calc.engine import Engine
from excel_mcp.operations import spill
from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio

HEAVY = "SUM(A1:A1000*A1:A1000)"


@pytest.fixture
def work(monkeypatch: pytest.MonkeyPatch) -> list[int]:
    """The units of work each charge spent."""
    spent: list[int] = []
    charge = Engine.charge

    def counted(self: Engine, units: int) -> None:
        charge(self, units)
        spent.append(units)

    monkeypatch.setattr(Engine, "charge", counted)
    return spent


async def test_the_steps_of_a_formula_share_one_limit(
    call_error: ToolCall, files: Path, monkeypatch: pytest.MonkeyPatch, work: list[int]
) -> None:
    monkeypatch.setattr(engine, "MAX_WORK", 50_000)
    book = Workbook()
    book.worksheets[0]["B1"] = "=" + "+".join([f"SUMPRODUCT({HEAVY})"] * 60)
    book.save(files / "book.xlsx")
    message = await call_error(
        "trace_formula", path="book.xlsx", sheet="Sheet", range="B1", direction="evaluate"
    )
    assert "too much to calculate" in message
    assert sum(work) <= 50_000


def _arrays(path: Path, formulas: int, ref: str = "{0}") -> None:
    book = Workbook()
    sheet = book.worksheets[0]
    for row in range(1, 1001):
        sheet.cell(row, 1, row)
    for index in range(formulas):
        cell = f"D{index * 3 + 1}"
        area = ref.format(cell, f"E{index * 3 + 2}")
        sheet[cell] = ArrayFormula(area, f"={HEAVY}")
    book.save(path)


async def test_the_array_formulas_of_a_workbook_share_one_limit(
    call: ToolCall, files: Path, monkeypatch: pytest.MonkeyPatch, work: list[int]
) -> None:
    monkeypatch.setattr(spill, "REFRESH_WORK", 50_000)
    monkeypatch.setattr("excel_mcp.operations.results.SAVE_WORK", 1)
    _arrays(files / "book.xlsx", 60, "{0}:{1}")
    await call("write_range", path="book.xlsx", sheet="Sheet", at="B1", rows=[[1]])
    assert sum(work) <= 50_001
    saved = load_workbook(files / "book.xlsx").worksheets[0]
    assert saved["D1"].value.text == f"={HEAVY}"  # the formula is kept for Excel to calculate


async def test_array_formulas_within_the_limit_are_all_calculated(
    call: ToolCall, files: Path
) -> None:
    _arrays(files / "book.xlsx", 20, "{0}:{1}")
    await call("write_range", path="book.xlsx", sheet="Sheet", at="A1", rows=[[2]])
    saved = load_workbook(files / "book.xlsx", data_only=True).worksheets[0]
    assert {saved[f"E{row * 3 + 2}"].value for row in range(20)} == {333_833_503}


async def test_array_formulas_that_together_cover_too_many_cells_are_refused(
    files: Path,
) -> None:
    from tests.test_cell_budget import call as call_with_limit

    _arrays(files / "book.xlsx", 3, "{0}:H1000")
    failed, message = await call_with_limit(
        files, "write_range", 11_000, path="book.xlsx", sheet="Sheet", at="B1", rows=[[1]]
    )
    assert failed
    assert "--max-loaded-cells" in message


async def test_calculated_fields_that_build_on_each_other_are_worked_out_once(
    call: ToolCall, files: Path, work: list[int]
) -> None:
    book = Workbook()
    for row in (["Region", "Sales"], ["North", 1], ["South", 2]):
        book.worksheets[0].append(row)
    book.create_sheet("Pivot")
    book.save(files / "book.xlsx")
    fields = [{"name": "F0", "formula": "=Sales"}, {"name": "F1", "formula": "=F0+Sales"}]
    fields += [{"name": f"F{n}", "formula": f"=F{n - 1}+F{n - 2}"} for n in range(2, 25)]
    await call(
        "create_pivot_table",
        path="book.xlsx",
        sheet="Pivot",
        source="Sheet!A1:B3",
        at="A3",
        row_fields=["Region"],
        calculated_fields=fields,
        value_fields=[{"field": "F24"}],
    )
    assert load_workbook(files / "book.xlsx")["Pivot"]["B4"].value == 121_393
    assert sum(work) < 10_000
