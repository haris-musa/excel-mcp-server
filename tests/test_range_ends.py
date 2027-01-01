"""Both ends of a range follow an edit when they are written apart: the sheet is named at each
end (``Data!A2:Data!A10``), or one end is a function (``INDEX(A1:A10,2):A10``).

The expected references are what Excel gives for the same edits. It moves each end by itself:
they keep their order, and a deleted one becomes #REF! instead of shortening the range."""

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_mcp.errors import InvalidFormulaError, UnsafeFormulaError
from excel_mcp.formulas import check_formula
from excel_mcp.operations.paste import _moved_formula
from excel_mcp.operations.sheet_refs import SheetCopyRefs, SheetRenameRefs
from excel_mcp.operations.shifting import Shifter
from excel_mcp.package.lines import Axis, LineEdit
from excel_mcp.rewrite import Mover
from excel_mcp.shared_translator import SharedTranslator
from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio

DOUBLED = "=SUM(Data!A2:Data!A10)"
INDEXED = "=SUM(INDEX(A1:A10,2):A10)"
SHEETS = {"data", "other", "jan", "mar"}


def shifted(formula: str, axis: Axis, at: int, count: int, *, delete: bool = False) -> str:
    return Shifter(LineEdit("Data", axis, at, count, delete), {}, SHEETS).formula(formula, "Data")


@pytest.mark.parametrize(
    ("formula", "inserted", "deleted"),
    [
        (DOUBLED, "=SUM(Data!A2:Data!A13)", "=SUM(Data!A2:Data!A8)"),
        ("=SUM('Data'!A2:'Data'!A10)", "=SUM('Data'!A2:'Data'!A13)", "=SUM('Data'!A2:'Data'!A8)"),
        ("=SUM(Data!$A$2:Data!$A10)", "=SUM(Data!$A$2:Data!$A13)", "=SUM(Data!$A$2:Data!$A8)"),
        ("=SUM(Data!A10:Data!A2)", "=SUM(Data!A13:Data!A2)", "=SUM(Data!A8:Data!A2)"),
        ("=SUM(Data!A5:Data!A6)", "=SUM(Data!A8:Data!A9)", "=SUM(Data!#REF!:Data!#REF!)"),
        ("=SUM(A1:A5:A10)", "=SUM(A1:A8:A13)", "=SUM(A1:A4:A8)"),
        (
            "=SUM(Data!A1:Data!A5:Data!A10)",
            "=SUM(Data!A1:Data!A8:Data!A13)",
            "=SUM(Data!A1:Data!#REF!:Data!A8)",
        ),
        ("=SUM(Start:A10)", "=SUM(Start:A13)", "=SUM(Start:A8)"),
        ("=SUM(A10:Start)", "=SUM(A13:Start)", "=SUM(A8:Start)"),
        ("=SUM(ZIP1:INDEX(A1:A10,2))", "=SUM(ZIP1:INDEX(A1:A13,2))", "=SUM(ZIP1:INDEX(A1:A8,2))"),
        (
            "=SUM(Sales[[#Headers],[Qty]]:L9)",
            "=SUM(Sales[[#Headers],[Qty]]:L12)",
            "=SUM(Sales[[#Headers],[Qty]]:L7)",
        ),
        (
            "=SUM((INDEX(A1:A10,2):A5,A4))",
            "=SUM((INDEX(A1:A13,2):A8,A4))",
            "=SUM((INDEX(A1:A8,2):#REF!,A4))",
        ),
        ("=SUM(Other!A2:Other!A10)", "=SUM(Other!A2:Other!A10)", "=SUM(Other!A2:Other!A10)"),
        (INDEXED, "=SUM(INDEX(A1:A13,2):A13)", "=SUM(INDEX(A1:A8,2):A8)"),
        ("=SUM(INDEX(A1:A10,2):$A$10)", "=SUM(INDEX(A1:A13,2):$A$13)", "=SUM(INDEX(A1:A8,2):$A$8)"),
        (
            "=SUM(INDEX(Data!A1:A10,2):Data!A10)",
            "=SUM(INDEX(Data!A1:A13,2):Data!A13)",
            "=SUM(INDEX(Data!A1:A8,2):Data!A8)",
        ),
        ("=SUM(OFFSET(A10,-3,0):A9)", "=SUM(OFFSET(A13,-3,0):A12)", "=SUM(OFFSET(A8,-3,0):A7)"),
        ("=SUM((A2):A10)", "=SUM((A2):A13)", "=SUM((A2):A8)"),
        ("=SUM(INDEX(A1:A10,2):A5)", "=SUM(INDEX(A1:A13,2):A8)", "=SUM(INDEX(A1:A8,2):#REF!)"),
        ('="Data!A2:Data!A10"&":A10"&A10', '="Data!A2:Data!A10"&":A10"&A13', None),
    ],
)
def test_both_ends_follow_rows(formula: str, inserted: str, deleted: str | None) -> None:
    assert shifted(formula, "rows", 5, 3) == inserted
    if deleted is not None:
        assert shifted(formula, "rows", 5, 2, delete=True) == deleted


def test_a_deleted_end_becomes_an_error() -> None:
    assert shifted(DOUBLED, "rows", 9, 3, delete=True) == "=SUM(Data!A2:Data!#REF!)"
    assert shifted(DOUBLED, "rows", 2, 2, delete=True) == "=SUM(Data!#REF!:Data!A8)"
    assert shifted("=SUM(A1:A5:A10)", "rows", 10, 1, delete=True) == "=SUM(A1:A5:#REF!)"


@pytest.mark.parametrize(
    ("formula", "inserted", "deleted"),
    [
        ("=SUM(Data!A2:Data!C10)", "=SUM(Data!A2:Data!D10)", "=SUM(Data!A2:Data!B10)"),
        ("=SUM(Data!A:C)", "=SUM(Data!A:D)", "=SUM(Data!A:B)"),
        ("=SUM(INDEX(A:A,2):B:C)", "=SUM(INDEX(A:A,2):C:D)", "=SUM(INDEX(A:A,2):B:B)"),
        # The ends are names, which are not columns TOP and LOW.
        ("=SUM(Data!Top:Data!Low)", "=SUM(Data!Top:Data!Low)", "=SUM(Data!Top:Data!Low)"),
        ("=SUM(Data!Top:Data!C5)", "=SUM(Data!Top:Data!D5)", "=SUM(Data!Top:Data!B5)"),
        ("=SUM(Data!A:Data!C)", "=SUM(Data!A:Data!C)", "=SUM(Data!A:Data!C)"),
        (
            "=SUM(Data!A1:Data!B2:Data!C3)",
            "=SUM(Data!A1:Data!C2:Data!D3)",
            "=SUM(Data!A1:Data!#REF!:Data!B3)",
        ),
        (
            "=SUM(INDEX(A1:C10,2,1):C10)",
            "=SUM(INDEX(A1:D10,2,1):D10)",
            "=SUM(INDEX(A1:B10,2,1):B10)",
        ),
    ],
)
def test_both_ends_follow_columns(formula: str, inserted: str, deleted: str) -> None:
    assert shifted(formula, "columns", 2, 1) == inserted
    assert shifted(formula, "columns", 2, 1, delete=True) == deleted


@pytest.mark.parametrize(
    ("formula", "copied"),
    [
        (DOUBLED, "=SUM(Data!B3:Data!B11)"),
        ("=SUM('My Sheet'!$A2:'My Sheet'!A$10)", "=SUM('My Sheet'!$A3:'My Sheet'!B$10)"),
        ("=SUM(INDEX(Data!A:$C,2,1):C9)", "=SUM(INDEX(Data!B:$C,2,1):D10)"),
        ("=SUM(Data!Top:Data!Low)", "=SUM(Data!Top:Data!Low)"),
        ("=SUM(Data!Top:Data!C5)", "=SUM(Data!Top:Data!D6)"),
        ("=SUM(A1:B2:C3)", "=SUM(B2:C3:D4)"),
        ("=SUM(Start:A10)", "=SUM(Start:B11)"),
        ("=SUM(INDEX(A:A,2):B:C)", "=SUM(INDEX(B:B,2):C:D)"),
        ("=SUM(INDEX(A:A,2):$2:4)", "=SUM(INDEX(B:B,2):$2:5)"),
        ("=SUM(Jan:Mar!A1:Jan:Mar!A10)", "=SUM(Jan:Mar!B2:Jan:Mar!B11)"),
        ("=SUM(Sales[[a:A1:b]]:INDEX(A1:A3,2))", "=SUM(Sales[[a:A1:b]]:INDEX(B2:B4,2))"),
        (INDEXED, "=SUM(INDEX(B2:B11,2):B11)"),
        ("=SUM(INDEX(Data!A1:A10,2):Data!A10)", "=SUM(INDEX(Data!B2:B11,2):Data!B11)"),
        ("=SUM(A2:INDEX(A1:A10,9))", "=SUM(B3:INDEX(B2:B11,9))"),
        ("=SUM(Data!A2:INDEX(Data!$A:$A,9))", "=SUM(Data!B3:INDEX(Data!$A:$A,9))"),
        ('="Data!A2:Data!A10"&A10', '="Data!A2:Data!A10"&B11'),
    ],
)
def test_both_ends_follow_a_copy(formula: str, copied: str) -> None:
    assert SharedTranslator(formula, "H1").translate_formula("I2") == copied
    assert Mover(1, 1).formula(formula, "Data") == copied


@pytest.mark.parametrize(
    ("formula", "transposed"),
    [
        ("=SUM(Data!A1:Data!A3)", "=SUM(Data!D5:Data!F5)"),
        ("=SUM(INDEX(A1:A3,2):A3)", "=SUM(INDEX(D5:F5,2):F5)"),
        ("=SUM(A1:INDEX(A1:A3,2))", "=SUM(D5:INDEX(D5:F5,2))"),
    ],
)
def test_both_ends_follow_a_transposed_copy(formula: str, transposed: str) -> None:
    # B1 to D6: the cell one to the left becomes the cell one above.
    assert _moved_formula(formula, (1, 2), (6, 4), transpose=True) == transposed


@pytest.mark.parametrize(
    ("formula", "renamed", "copied"),
    [
        (DOUBLED, "=SUM('New Data'!A2:'New Data'!A10)", "=SUM('Two'!A2:'Two'!A10)"),
        (
            "=SUM(INDEX(Data!A:A,2):Data!A10)",
            "=SUM(INDEX('New Data'!A:A,2):'New Data'!A10)",
            "=SUM(INDEX('Two'!A:A,2):'Two'!A10)",
        ),
        (
            "=SUM(Data!A2:Data!#REF!)",
            "=SUM('New Data'!A2:'New Data'!#REF!)",
            "=SUM('Two'!A2:'Two'!#REF!)",
        ),
        ("=SUM(Other!A2:Other!A10)", "=SUM(Other!A2:Other!A10)", "=SUM(Other!A2:Other!A10)"),
        ('="Data!A2:Data!A10"', '="Data!A2:Data!A10"', '="Data!A2:Data!A10"'),
    ],
)
def test_both_ends_name_the_renamed_or_copied_sheet(
    formula: str, renamed: str, copied: str
) -> None:
    assert SheetRenameRefs("Data", "New Data", SHEETS).formula(formula, "Rep") == renamed
    assert SheetCopyRefs("Data", "Two", {}, SHEETS).formula(formula, "Data") == copied


def test_a_sheet_with_the_name_before_a_deleted_end_can_be_renamed() -> None:
    assert SheetRenameRefs("Start", "New", {"start"}).formula("=SUM(Start:#REF!)", "Rep") == (
        "=SUM(Start:#REF!)"
    )


def test_the_formula_gate_checks_the_sheet_after_a_function() -> None:
    check_formula("=SUM(INDEX(Data!A1:A10,2):Data!A10)", ["Data"])
    for sheet in ("Nope", "[1]Data", "'[Book.xlsx]Data'"):
        with pytest.raises(UnsafeFormulaError):
            check_formula(f"=SUM(INDEX(Data!A1:A10,2):{sheet}!A10)", ["Data"])
    for end in (
        '_xlfn.WEBSERVICE("http://a")',
        "#REF![1]Data!A1",
        "Data![1]Data!INDEX(A1,1)",
        "[1]Data:Data!A1",
    ):
        for start in ("INDEX(A1:A9,2)", "A1", "INDEX(A1:A9,2):#REF!", "Sales[Qty]"):
            with pytest.raises((UnsafeFormulaError, InvalidFormulaError)):
                check_formula(f"=SUM({start}:{end})", ["Data"])
    for formula in ("=SUM([1]::Data!A1)", "=SUM([1]x::Data!A1)", '=HYPERLINK("#Nope::Data!A1")'):
        with pytest.raises(UnsafeFormulaError):
            check_formula(formula, ["Data"])


@pytest.fixture
def book(files: Path) -> Path:
    workbook = Workbook()
    data = workbook.worksheets[0]
    data.title = "Data"
    for number in range(1, 11):
        data.append([number])
    data["C1"], data["C2"] = DOUBLED, INDEXED
    workbook.create_sheet("Rep")["A1"] = "=SUM(INDEX(Data!A1:A10,2):Data!A10)"
    path = files / "book.xlsx"
    workbook.save(path)
    return path


def _formulas(path: Path) -> list[object]:
    workbook = load_workbook(path)
    data, rep = workbook.worksheets
    return [data["C1"].value, data["C2"].value, rep["A1"].value]


async def test_the_tools_keep_the_range(call: ToolCall, book: Path) -> None:
    name = {"path": "book.xlsx", "name": "Last"}
    await call("set_defined_name", **name, refers_to="OFFSET(Data!$A$1,1,0):Data!$A$10")
    lines = {"path": "book.xlsx", "sheet": "Data", "axis": "rows"}
    await call("insert_rows_or_columns", **lines, start=5, count=3)
    assert _formulas(book) == [
        "=SUM(Data!A2:Data!A13)",
        "=SUM(INDEX(A1:A13,2):A13)",
        "=SUM(INDEX(Data!A1:A13,2):Data!A13)",
    ]
    await call("rename_sheet", path="book.xlsx", sheet="Data", new_name="Sales")
    await call("delete_rows_or_columns", **{**lines, "sheet": "Sales"}, start=5, count=3)
    assert _formulas(book) == [
        "=SUM(Sales!A2:Sales!A10)",
        INDEXED,
        "=SUM(INDEX(Sales!A1:A10,2):Sales!A10)",
    ]
    names = load_workbook(book).defined_names
    assert names["Last"].attr_text == "OFFSET(Sales!$A$1,1,0):Sales!$A$10"


async def test_deleting_the_end_after_a_function_leaves_an_error_there(
    call: ToolCall, book: Path
) -> None:
    lines = {"path": "book.xlsx", "sheet": "Data", "axis": "rows"}
    await call("delete_rows_or_columns", **lines, start=9, count=2)
    left = [
        "=SUM(Data!A2:Data!#REF!)",
        "=SUM(INDEX(A1:A8,2):#REF!)",
        "=SUM(INDEX(Data!A1:A8,2):Data!#REF!)",
    ]
    assert _formulas(book) == left
    # A workbook that holds such a formula can still be edited.
    await call("insert_rows_or_columns", **lines, start=20)
    assert _formulas(book) == left
    await call("rename_sheet", path="book.xlsx", sheet="Data", new_name="Sales")
    assert _formulas(book) == [str(formula).replace("Data", "Sales") for formula in left]


async def test_sorted_rows_keep_their_ranges(call: ToolCall, files: Path) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    for row, number in enumerate((3, 1, 2), 1):
        sheet.append([number, number, f"=SUM(A{row}:INDEX(A{row}:B{row},2))"])
    workbook.save(files / "sort.xlsx")
    sort = {"path": "sort.xlsx", "sheet": "Sheet", "range": "A1:C3", "has_header": False}
    await call("sort_range", **sort, sort_by=[{"column": "A"}])
    cells = load_workbook(files / "sort.xlsx")["Sheet"]
    assert [cells[f"C{row}"].value for row in (1, 2, 3)] == [
        f"=SUM(A{row}:INDEX(A{row}:B{row},2))" for row in (1, 2, 3)
    ]


async def test_a_range_with_its_sheet_at_both_ends_is_calculated(
    call: ToolCall, book: Path, request: pytest.FixtureRequest
) -> None:
    if request.config.getoption("--lazy-sheets"):
        pytest.skip("a sheet this large is not calculated")
    results = {
        DOUBLED: 54,
        "=SUM(Data!A10:Data!A2)": 54,
        "=SUM(Data!A1:Data!A2:Data!A4)": 10,
        '=SUM(INDIRECT("Data!A2:Data!A10"))': 54,
        "=SUM(Data!A2:Data!#REF!)": "#REF!",
        # Nothing is guessed for a range between names, tables or sheets.
        "=SUM(Data!Top:Data!Low)": None,
        "=SUM(Data!A2:Sales[Qty])": None,
        "=SUM(Data!A2:Rep!A10)": None,
        "=SUM(Start:Data!A10)": None,
    }
    rows = [[formula] for formula in results]
    await call("write_range", path="book.xlsx", sheet="Rep", at="B1", rows=rows)
    rep = load_workbook(book, data_only=True)["Rep"]
    assert [rep[f"B{row}"].value for row in range(1, len(rows) + 1)] == list(results.values())


@pytest.mark.parametrize(
    ("formula", "moved", "copied"),
    [
        ("=SUM(ZIP1:INDEX(A1:A10,2))", "=SUM(ZIP1:INDEX(A1:A13,2))", "=SUM(ZIP1:INDEX(B2:B11,2))"),
        ("=ZIP1+XFE10+A1048577", "=ZIP1+XFE10+A1048577", "=ZIP1+XFE10+A1048577"),
        ("=SUM(ZIP1:A10)", "=SUM(ZIP1:A13)", "=SUM(ZIP1:B11)"),
        ("=SUM(A10:ZIP1)", "=SUM(A13:ZIP1)", "=SUM(B11:ZIP1)"),
        ("=SUM(A9999999:A10)", "=SUM(A9999999:A13)", "=SUM(A9999999:B11)"),
        ("=SUM(XFD10:A10)", "=SUM(XFD13:A13)", "=SUM(#REF!)"),
        # A name or a cell before a sheet, which is not one reference on several sheets.
        ("=SUM(Start:Data!A10)", "=SUM(Start:Data!A13)", "=SUM(Start:Data!B11)"),
        ("=SUM(A2:Data!A10)", "=SUM(A2:Data!A13)", "=SUM(B3:Data!B11)"),
        ("=SUM(A:C:Data!D10)", "=SUM(A:C:Data!D13)", "=SUM(B:D:Data!E11)"),
        ("=SUM(Jan:Data!A10)", "=SUM(Jan:Data!A10)", "=SUM(Jan:Data!B11)"),
    ],
)  # fmt: skip
def test_names_at_the_start_or_end_of_a_range(formula: str, moved: str, copied: str) -> None:
    assert shifted(formula, "rows", 5, 3) == moved
    assert Mover(1, 1).formula(formula, "Data") == copied


@pytest.mark.parametrize(
    ("formula", "renamed"),
    [
        ("=SUM(Start:Data!A10)", "=SUM(Start:'New Data'!A10)"),
        ("=SUM(A2:Data!A10:A12)", "=SUM(A2:'New Data'!A10:A12)"),
        ("=SUM(Jan:Data!A1)", "=SUM('Jan:New Data'!A1)"),
        ("=SUM(Data!A:C:Data!D5)", "=SUM('New Data'!A:C:'New Data'!D5)"),
    ],
)
def test_a_range_from_a_name_to_a_renamed_sheet(formula: str, renamed: str) -> None:
    assert SheetRenameRefs("Data", "New Data", SHEETS).formula(formula, "Rep") == renamed


async def test_edits_rewrite_a_range_from_a_cell_or_name_to_a_sheet(
    call: ToolCall, book: Path
) -> None:
    await call("set_defined_name", path="book.xlsx", name="Start", refers_to="Data!$A$2")
    workbook = load_workbook(book)
    workbook["Data"]["C1"] = "=SUM(A2:Data!A10)"
    workbook["Data"]["C2"] = "=SUM(Start:Data!A10)"
    workbook.save(book)
    await call(
        "insert_rows_or_columns", path="book.xlsx", sheet="Data", axis="rows", start=5, count=3
    )
    await call("rename_sheet", path="book.xlsx", sheet="Data", new_name="New Data")
    assert _formulas(book)[:2] == ["=SUM(A2:'New Data'!A13)", "=SUM(Start:'New Data'!A13)"]
