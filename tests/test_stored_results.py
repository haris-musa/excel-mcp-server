"""Formulas are saved with the results the calculator gets for them, as Excel saves them, so
readers that do not calculate (Protected View, previews, openpyxl) show them."""

from pathlib import Path
from xml.etree import ElementTree

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_mcp.operations import results
from tests.conftest import ToolCall, lazily
from tests.package_support import read_parts, sheet_part

pytestmark = pytest.mark.anyio

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
BUDGET = [
    ["Item", "Amount"],
    ["Hardware", 25000],
    ["Training", 8750.5],
    ["Licences", 12000],
    ["Reserve", 3000],
    ["Total", "=SUM(B2:B5)"],
]


@pytest.fixture
def book(files: Path) -> Path:
    workbook = Workbook()
    workbook.worksheets[0].title = "S"
    workbook.create_sheet("Other")
    path = files / "book.xlsx"
    workbook.save(path)
    return path


async def _write(call: ToolCall, at: str, rows: list[list[object]], sheet: str = "S") -> None:
    await call("write_range", path="book.xlsx", sheet=sheet, at=at, rows=rows)


def _results(path: Path, sheet: str = "S") -> dict[str, object]:
    return {
        cell.coordinate: cell.value
        for row in load_workbook(path, data_only=True)[sheet].iter_rows()
        for cell in row
        if cell.value is not None
    }


def _cell(path: Path, ref: str, sheet: str = "S") -> ElementTree.Element:
    parts = read_parts(path)
    root = ElementTree.fromstring(parts[sheet_part(parts, sheet)])
    found = root.find(f".//{{{MAIN}}}c[@r='{ref}']")
    assert found is not None
    return found


async def test_the_total_is_stored_and_excel_still_recalculates(call: ToolCall, book: Path) -> None:
    await _write(call, "A1", BUDGET)

    assert _results(book)["B6"] == 48750.5
    assert load_workbook(book)["S"]["B6"].value == "=SUM(B2:B5)"
    assert load_workbook(book).calculation.fullCalcOnLoad


async def test_results_are_stored_with_the_type_excel_gives_them(
    call: ToolCall, book: Path
) -> None:
    await _write(call, "A1", [[2, 0, "=A1*3", '=A1&"x"', "=A1>1", "=A1/B1", '=""']])

    assert _results(book) == {"A1": 2, "B1": 0, "C1": 6, "D1": "2x", "E1": True, "F1": "#DIV/0!"}
    kinds = {ref: _cell(book, ref).get("t") for ref in ["C1", "D1", "E1", "F1", "G1"]}
    assert kinds == {"C1": None, "D1": "str", "E1": "b", "F1": "e", "G1": "str"}
    assert _cell(book, "G1").findtext(f"{{{MAIN}}}v") == ""


async def test_results_follow_the_cells_they_use(
    call: ToolCall, book: Path, request: pytest.FixtureRequest
) -> None:
    if request.config.getoption("--lazy-sheets"):
        pytest.skip("a large sheet edited in place stores no results")
    await _write(call, "A1", BUDGET)
    await _write(call, "A1", [["=S!B6*2"]], sheet="Other")

    await _write(call, "B2", [[0]])

    assert _results(book)["B6"] == 23750.5
    assert _results(book, "Other")["A1"] == 47501


async def test_a_formula_the_calculator_cannot_reproduce_stores_nothing(
    call: ToolCall, book: Path
) -> None:
    await _write(call, "A1", [[1, "=RAND()", "=B1+A1", '=INFO("osversion")', "=A1+1"]])

    assert _results(book) == {"A1": 1, "E1": 2}
    assert not _cell(book, "B1").findtext(f"{{{MAIN}}}v")


async def test_a_workbook_beyond_the_work_limit_is_saved_without_results(
    call: ToolCall, book: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(results, "SAVE_WORK", 10)
    rows = [[n, f"=SUM(A$1:A{n})"] for n in range(1, 41)]

    await _write(call, "A1", rows)

    stored = _results(book)
    assert all(stored.get(f"B{n}") in (None, n * (n + 1) // 2) for n in range(1, 41))
    assert stored.get("B40") is None
    assert load_workbook(book)["S"]["B40"].value == "=SUM(A$1:A40)"


async def test_a_large_sheet_edited_in_place_stores_no_results_yet(
    call: ToolCall, book: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    await _write(call, "A1", BUDGET)
    with lazily(monkeypatch):
        await _write(call, "B2", [[0]])

    assert "B6" not in _results(book)
    assert (await call("read_range", path="book.xlsx", sheet="S", range="B6"))["values"] == [
        [23750.5]
    ]


async def test_array_formulas_keep_their_results(call: ToolCall, book: Path) -> None:
    workbook = load_workbook(book)
    sheet = workbook["S"]
    for ref, area, formula in [
        ("D1", "D1", "=SUM(A1:A2*B1:B2)"),
        ("D2", "D2:D4", "=B1:B3*2"),
        ("E1", "E1", '=IF(B2>3,"yes","no")'),
        ("E2", "E2", "=1/(B3:B4)"),
        ("E3", "E3", "=B2>3"),
        ("F1", "F1:G2", "=A1:A2+1"),
    ]:
        sheet[ref] = ArrayFormula(area, formula)
    workbook.save(book)

    await _write(call, "A1", [[1, 3], [2, 4], [None, 0]])

    stored = {ref: value for ref, value in _results(book).items() if ref[0] in "DEFG"}
    assert stored == {
        "D1": 11,
        "D2": 6,
        "D3": 8,
        "D4": 0,
        "E1": "yes",
        "E2": "#DIV/0!",
        "E3": True,
        "F1": 2,
        "F2": 3,
        "G1": 2,
        "G2": 3,
    }


async def test_results_of_array_formulas_over_several_cells(call: ToolCall, book: Path) -> None:
    workbook = load_workbook(book)
    sheet = workbook["S"]
    for ref, area, formula in [
        ("A1", "A1:B2", "=1/{1;0}"),
        ("A4", "A4:B6", "={10;20}"),
        ("A8", "A8:B9", "=SUM(ROW())"),
        ("A11", "A11:B12", "=SUM(COLUMN())"),
    ]:
        sheet[ref] = ArrayFormula(area, formula)
    sheet["G1"], sheet["G2"] = "=ISERROR(B2)", "=SUM(A1:B2)"
    sheet["G3"], sheet["G4"] = "=ROWS(_xlfn.ANCHORARRAY(A4))", "=COLUMNS(_xlfn.ANCHORARRAY(A4))"
    workbook.save(book)

    await _write(call, "J9", [["x"]])

    stored = _results(book)
    assert [stored[ref] for ref in ("G1", "G2", "G3", "G4")] == [True, "#DIV/0!", 3, 2]
    assert [_cell(book, ref).get("t") for ref in ("B2", "A6", "B6")] == ["e", "e", "e"]
    assert {stored[ref] for ref in ("A8", "B8", "A9", "B9")} == {17}
    assert {stored[ref] for ref in ("A11", "B11", "A12", "B12")} == {3}


async def test_a_spill_over_a_whole_row_is_left_to_excel(call: ToolCall, book: Path) -> None:
    await _write(call, "A1", [[5]], sheet="Other")
    await _write(call, "D4", [["=Other!1:1+1"], ["=COLUMNS(D4#)"]])
    assert not {"D4", "D5"} & set(_results(book))


async def test_formulas_that_use_a_dropped_array_result_store_none(
    call: ToolCall, book: Path
) -> None:
    workbook = load_workbook(book)
    sheet = workbook["S"]
    sheet["B1"] = ArrayFormula("B1:B3", "=Other!A:A+1")
    sheet["C1"], sheet["C2"] = "=B2+10", "=SUM(B1:B3)"
    workbook.save(book)

    await _write(call, "A1", [[1], [3]], sheet="Other")

    assert not {"B1", "B2", "C1", "C2"} & set(_results(book))
