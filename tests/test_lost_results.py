"""Results and dates that a read, a copy or an unrelated edit used to lose or change."""

import re
from collections.abc import Callable
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.config import Limits
from tests.conftest import ToolCall, lazily, server_for
from tests.package_support import read_parts, text, write_parts

pytestmark = pytest.mark.anyio

BOOK = {"path": "t.xlsx", "sheet": "Data"}
SHEET = "xl/worksheets/sheet1.xml"


@pytest.fixture
def save(files: Path) -> Callable[..., Path]:
    """Save a workbook whose sheet ``fill`` has filled, as a program that calculates nothing."""

    def run(fill: Callable[[Worksheet], object], *, mac: bool = False) -> Path:
        workbook = Workbook()
        if mac:
            workbook.epoch = CALENDAR_MAC_1904
        sheet = workbook.worksheets[0]
        sheet.title = "Data"
        fill(sheet)
        workbook.save(files / "t.xlsx")
        return files / "t.xlsx"

    return run


def column(path: Path, letter: str) -> list[object]:
    return [cell.value for cell in load_workbook(path)["Data"][letter]]


def stored(path: Path, cell: str) -> str:
    """The cell's XML."""
    found = re.search(rf'<c r="{cell}"[^>]*?(?:/>|>.*?</c>)', text(read_parts(path), SHEET), re.S)
    assert found
    return found[0]


# -- long text in a range whose formula results are used -----------------------------------


def long_text(sheet: Worksheet) -> None:
    sheet["A1"], sheet["A2"], sheet["A3"] = "=1+1", "x" * 800, "=2+2"


async def test_pasting_values_beside_long_text(call: ToolCall, save: Callable[..., Path]) -> None:
    path = save(long_text)
    await call("copy_range", **BOOK, range="A1:A3", at="C1", paste="values")
    assert column(path, "C") == [2, "x" * 800, 4]


async def test_filtering_and_removing_duplicates_beside_long_text(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    def fill(sheet: Worksheet) -> None:
        for row in (["Key", "Note"], ["=1+1", "x" * 1500], ["=2+2", "y"], ["=3+3", "y"]):
            sheet.append(row)

    path = save(fill)
    above = {"operator": "greater_than", "value": 5}
    criteria = {"column": "Key", "type": "compare", "conditions": [above]}
    layout = {"auto_filter": {"range": "A1:B4", "filters": [criteria]}}
    await call("set_sheet_layout", **BOOK, layout=layout)
    rows = load_workbook(path)["Data"].row_dimensions
    assert [rows[row].hidden for row in (2, 3, 4)] == [True, True, False]

    save(fill)
    await call(
        "transform_range",
        **BOOK,
        range="A1:B4",
        transform={"operation": "remove_duplicates", "columns": ["Key"]},
    )
    assert column(path, "A") == ["Key", "=1+1", "=2+2", "=3+3"]


async def test_text_past_the_limit_of_a_call_is_refused(
    files: Path, save: Callable[..., Path]
) -> None:
    from mcp import Client

    path = save(long_text)
    before = path.read_bytes()
    async with Client(server_for([files], limits=Limits(max_cells=3))) as client:
        arguments = {**BOOK, "range": "A1:A3", "at": "C1", "paste": "values"}
        result = await client.call_tool("copy_range", arguments)
    assert result.is_error
    assert "more than 768 characters of text" in str(result.content)
    assert path.read_bytes() == before


# -- stored results in the rows of a large sheet that an edit leaves alone -----------------


def put_cells(path: Path, *cells: str) -> None:
    """Give the empty sheet one cell of XML in each row."""
    parts = read_parts(path)
    rows = "".join(f'<row r="{n}">{c}</row>' for n, c in enumerate(cells, 1)).encode()
    empty = re.compile(rb"<sheetData\s*/>|<sheetData></sheetData>")
    assert empty.search(parts[SHEET])
    parts[SHEET] = empty.sub(b"<sheetData>" + rows + b"</sheetData>", parts[SHEET])
    write_parts(path, parts)


@pytest.mark.parametrize("gap", ["", "\n  "], ids=["as_excel", "indented"])
async def test_an_edit_elsewhere_keeps_text_results(
    call: ToolCall, save: Callable[..., Path], monkeypatch: pytest.MonkeyPatch, gap: str
) -> None:
    path = save(lambda sheet: None)
    kinds = [
        ('"a"&amp;"b"', ' t="str"', "<v>ab</v>"),
        ("1=1", ' t="b"', "<v>1</v>"),
        ("1/0", ' t="e"', "<v>#DIV/0!</v>"),
        ("1+1", "", "<v>2</v>"),
        ('""', ' t="str"', "<v></v>"),
        ('" a"', ' t="str"', '<v xml:space="preserve"> a</v>'),
    ]
    cells = [
        f'<c r="A{row}"{kind}>{gap}<f>{formula}</f>{gap}{value}{gap}</c>'
        for row, (formula, kind, value) in enumerate(kinds * 2, start=1)
    ]
    put_cells(path, *cells)
    expected = [["ab"], [True], ["#DIV/0!"], [2], [""], [" a"]] * 2
    assert (await call("read_range", **BOOK, range="A1:A12"))["values"] == expected

    with lazily(monkeypatch):
        await call("write_range", **BOOK, at="C1", rows=[["note"]])
        assert re.sub(r"\s+<", "<", stored(path, "A7")) == '<c r="A7"><f>"a"&amp;"b"</f></c>'
        assert (await call("read_range", **BOOK, range="A1:A12"))["values"] == expected
        await call("copy_range", **BOOK, range="A7:A12", at="D7", paste="values")
        assert column(path, "D")[6:] == ["ab", True, "#DIV/0!", 2, None, " a"]


@pytest.mark.parametrize("unusual", [False, True], ids=["as_text", "by_openpyxl"])
async def test_a_text_type_without_a_result_is_no_empty_text(
    call: ToolCall, save: Callable[..., Path], unusual: bool
) -> None:
    """Earlier versions saved this for text results, so such files are around."""
    path = save(lambda sheet: None)
    extra = ' cm="0"' if unusual else ""
    put_cells(path, f'<c r="A1"{extra} t="str"><f>"a"&amp;"b"</f></c>')
    assert (await call("read_range", **BOOK, range="A1"))["values"] == [["ab"]]


# -- array formulas that were never calculated ---------------------------------------------


def arrays(sheet: Worksheet) -> None:
    for row in range(1, 5):
        sheet.cell(row, 1, row)
    sheet["C1"] = ArrayFormula("C1:C4", "=A1:A4*2")
    sheet["D1"] = ArrayFormula("D1:E4", "=A1:A3+0.5")
    sheet["F1"] = ArrayFormula("F1:F4", "=ROW()")
    sheet["C2"].number_format = "yyyy-mm-dd"


async def test_every_cell_of_an_array_formula_is_calculated(
    call: ToolCall, files: Path, save: Callable[..., Path]
) -> None:
    save(arrays)
    await call("export_csv", **BOOK, csv_path="t.csv")
    assert (files / "t.csv").read_text().split() == [
        "1,,2,1.5,1.5,1",
        "2,,1900-01-04,2.5,2.5,2",
        "3,,6,3.5,3.5,3",
        "4,,8,#N/A,#N/A,4",
    ]
    page = await call("read_range", **BOOK, range="C3:E4")
    assert page["values"] == [[6, 3.5, 3.5], [8, "#N/A", "#N/A"]]


async def test_formulas_that_use_the_cells_of_an_array_formula(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    def fill(sheet: Worksheet) -> None:
        sheet["A1"], sheet["A2"], sheet["A3"] = 1, 2, 3
        sheet["B1"] = ArrayFormula("B1:B3", "=A1:A3*2")
        for row, formula in enumerate(
            ["=SUM(B1:B3)", "=_xlfn.LET(_xlpm.a,1,B3+_xlpm.a)", "=SUM(E:E)"], start=1
        ):
            sheet.cell(row, 3, formula)
        sheet["E2"] = ArrayFormula("E2:E6", "=B2")

    save(fill)
    read = await call("read_range", **BOOK)
    assert read["range"] == "A1:E6"
    assert read["values"] == [
        [1, 2, 12],
        [2, 4, 7, None, 4],
        [3, 6, 20, None, 4],
        *[[None, None, None, None, 4]] * 3,
    ]


async def test_an_array_formula_that_cannot_be_calculated_is_reported(
    call: ToolCall, save: Callable[..., Path], call_error: ToolCall
) -> None:
    def fill(sheet: Worksheet) -> None:
        sheet["C1"] = ArrayFormula("C1:C4", '=CUBEVALUE("x")')
        sheet["D1"] = "=C2+10"

    save(fill)
    assert "D1" in (await call("read_range", **BOOK, range="D1"))["uncalculated"]
    assert list((await call("read_range", **BOOK, range="C2:C4"))["uncalculated"]) == [
        "C2",
        "C3",
        "C4",
    ]
    error = await call_error("copy_range", **BOOK, range="C2:C4", at="E1", paste="values")
    assert "C2, C3, C4 is unknown" in error


async def test_pasting_values_of_a_part_of_an_array_formula(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    path = save(arrays)
    await call("copy_range", **BOOK, range="C3:D4", at="H1", paste="values", skip_blanks=True)
    sheet = load_workbook(path)["Data"]
    assert [[cell.value for cell in row] for row in sheet["H1:I2"]] == [[6, 3.5], [8, "#N/A"]]
    assert sheet["I2"].data_type == "e"


async def test_cells_missing_beside_stored_results_of_an_array_formula(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    """Earlier versions stored no result for a text without characters in such a cell."""
    path = save(lambda sheet: None)
    formula = "<f t='array' ref='A1:A4'>IF(ROW(A1:A4)=2,\"\",ROW(A1:A4))</f>"
    first = (
        f'<c r="A1">{formula}<v>1</v></c><c r="B1"><f>A3+10</f></c><c r="C1"><f>SUM(A:A)</f></c>'
    )
    put_cells(path, first, '<c r="A2"/>')
    assert (await call("read_range", **BOOK))["values"] == [[1, 13, 8], [""], [3], [4]]


async def test_pasting_values_a_dynamic_array_formula_spilled(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    path = save(lambda sheet: None)
    await call("write_range", **BOOK, at="A1", rows=[["=SEQUENCE(3)", None, 88], [None, None, 99]])
    parts = read_parts(path)
    parts[SHEET] = re.sub(rb'<c r="A[23]".*?</c>', b"", parts[SHEET])
    write_parts(path, parts)
    await call("copy_range", **BOOK, range="A2:A3", at="C1", paste="values")
    assert column(path, "C")[:2] == [2, 3]


async def test_a_pivot_table_of_cells_of_an_array_formula(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    def fill(sheet: Worksheet) -> None:
        sheet["A1"] = ArrayFormula("A1:A4", '="k"')
        sheet["B2"], sheet["B3"], sheet["B4"] = 1, 2, 3
        sheet["A2"], sheet["B2"] = "Key", "Value"

    path = save(fill)
    fields = {"row_fields": ["Key"], "value_fields": [{"field": "Value"}]}
    arguments = {"source": "A2:B4", "at": "E1", **fields}
    await call("create_pivot_table", **BOOK, **arguments)
    assert "k" in column(path, "E")


async def test_calculated_text_counts_against_the_limit_of_a_call(
    files: Path, save: Callable[..., Path]
) -> None:
    from mcp import Client

    save(lambda sheet: sheet.__setitem__("A1", ArrayFormula("A1:A3", '=REPT("x",500)')))
    async with Client(server_for([files], limits=Limits(max_cells=3))) as client:
        arguments = {**BOOK, "range": "A2:A3", "at": "C1", "paste": "values"}
        result = await client.call_tool("copy_range", arguments)
    assert result.is_error
    assert "more than 768 characters of text" in str(result.content)


async def test_overlapping_array_formulas_are_refused(
    call_error: ToolCall, save: Callable[..., Path]
) -> None:
    def fill(sheet: Worksheet) -> None:
        for row in range(1, 4):
            sheet.cell(row, 1, ArrayFormula("A1:A9", "=1"))

    save(fill)
    assert "overlap" in await call_error("read_range", **BOOK, range="A1:A9")


@pytest.mark.parametrize("dynamic", [False, True])
async def test_rows_with_a_part_of_an_array_formula_do_not_move(
    call: ToolCall, call_error: ToolCall, save: Callable[..., Path], dynamic: bool
) -> None:
    def fill(sheet: Worksheet) -> None:
        for row in (["k", "j"], [None, 20], [None, 20], [None, 10]):
            sheet.append(row)
        if not dynamic:
            sheet["A2"] = ArrayFormula("A2:A4", "={1;2;3}")

    path = save(fill)
    if dynamic:
        await call("write_range", **BOOK, at="A2", rows=[["=SEQUENCE(3)"]])
    before = path.read_bytes()
    area = {**BOOK, "range": "A3:B4"}
    transform = {"operation": "remove_duplicates", "has_header": False}
    error = await call_error("transform_range", **area, transform=transform)
    assert "A2 holds an array" in error
    error = await call_error("sort_range", **area, sort_by=[{"column": "B"}], has_header=False)
    assert "A2 holds an array" in error
    assert path.read_bytes() == before


async def test_rows_below_a_header_from_an_array_formula_move(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    def fill(sheet: Worksheet) -> None:
        for row in ([None, "Value"], [3, 1], [1, 2], [3, 1]):
            sheet.append(row)
        sheet["A1"] = ArrayFormula("A1:B1", '={"Key","Value"}')

    path = save(fill)
    transform = {"operation": "remove_duplicates"}
    await call("transform_range", **BOOK, range="A1:B4", transform=transform)
    await call("sort_range", **BOOK, range="A1:B3", sort_by=[{"column": "A"}])
    assert column(path, "A")[1:3] == [1, 3]


# -- dates that Python has no date for -----------------------------------------------------

NO_DATES = [(False, 60), (False, 60.5), (False, 2_958_466), (False, 1e10), (True, 2_957_004)]


@pytest.mark.parametrize("number_format", ["yyyy-mm-dd", "General"])
@pytest.mark.parametrize(("mac", "serial"), NO_DATES)
async def test_a_number_without_a_date_stays_as_it_is(
    call: ToolCall, files: Path, save: Callable[..., Path], mac: bool, serial: float,
    number_format: str,
) -> None:  # fmt: skip
    def fill(sheet: Worksheet) -> None:
        sheet["A1"], sheet["B1"] = serial, f"={serial}"
        sheet["A1"].number_format = sheet["B1"].number_format = number_format

    path = save(fill, mac=mac)
    assert (await call("read_range", **BOOK, range="A1:B1"))["values"] == [[serial, serial]]
    await call("write_range", **BOOK, at="D1", rows=[["note"]])
    written = re.search("<v>(.*)</v>", stored(path, "A1"))
    assert written and float(written[1]) == serial
    assert (await call("read_range", **BOOK, range="A1:B1"))["values"] == [[serial, serial]]
    await call("copy_range", **BOOK, range="B1", at="C1", paste="values")
    written = re.search("<v>(.*)</v>", stored(path, "C1"))
    assert written and float(written[1]) == serial


async def test_the_days_around_29_february_1900(
    call: ToolCall, files: Path, save: Callable[..., Path]
) -> None:
    def fill(sheet: Worksheet) -> None:
        for row, serial in enumerate((59, 60, 61, 2_958_465, 2_958_466), start=1):
            sheet.cell(row, 1, serial).number_format = "yyyy-mm-dd"
            sheet.cell(row, 2, f"={serial}").number_format = "yyyy-mm-dd"

    save(fill)
    await call("export_csv", **BOOK, csv_path="t.csv", formatted=True)
    days = ["1900-02-28", "1900-02-29", "1900-03-01", "9999-12-31", "#" * 255]
    assert (files / "t.csv").read_text().split() == [f"{day},{day}" for day in days]


# -- text that looks like a formula --------------------------------------------------------


async def test_text_that_looks_like_a_formula_is_read_as_it_is(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    typed = "=abc  def _xlfn.IFS(1)"

    def fill(sheet: Worksheet) -> None:
        sheet["A1"] = typed
        sheet["A1"].data_type = "s"
        sheet["A2"] = f'="{typed}"'
        sheet["A3"] = "=_xlfn.IFS(TRUE,1)"

    path = save(fill)
    assert (await call("read_range", **BOOK))["values"] == [[typed], [typed], [1]]
    formulas = (await call("read_range", **BOOK, mode="formulas"))["values"]
    assert formulas == [[typed], [f'="{typed}"'], ["=IFS(TRUE,1)"]]
    found = await call("find_cells", **BOOK, query="abc  def")
    assert found["matches"] == {"Data": {"A1": typed}}
    await call("copy_range", **BOOK, range="A2", at="C1", paste="values")
    assert load_workbook(path)["Data"]["C1"].value == typed


# -- the first day of the 1904 date system -------------------------------------------------


async def test_the_first_day_of_1904_as_stored(call: ToolCall, save: Callable[..., Path]) -> None:
    formats = ["yyyy-mm-dd", "yyyy-mm-dd hh:mm", "hh:mm"]

    def fill(sheet: Worksheet) -> None:
        for col, number_format in enumerate(formats, start=1):
            sheet.cell(1, col, 0.5 if "h" in number_format else 0).number_format = number_format

    expected = ["1904-01-01", "1904-01-01T12:00:00", "12:00:00"]
    save(fill, mac=True)
    assert (await call("read_range", **BOOK))["values"] == [expected]
    found = await call("find_cells", **BOOK, query="1904-01-01")
    assert found["matches"] == {"Data": {"A1": expected[0], "B1": expected[1]}}

    save(fill)
    assert (await call("read_range", **BOOK))["values"] == [["00:00:00", "12:00:00", "12:00:00"]]


async def test_filtering_for_the_first_day_of_1904(
    call: ToolCall, save: Callable[..., Path]
) -> None:
    def fill(sheet: Worksheet) -> None:
        for row, value in enumerate(["Day", 0, 1, "=0"], start=1):
            sheet.cell(row, 1, value).number_format = "yyyy-mm-dd"

    path = save(fill, mac=True)
    criteria = {"column": "Day", "type": "values", "values": ["1904-01-01"]}
    layout = {"auto_filter": {"range": "A1:A4", "filters": [criteria]}}
    await call("set_sheet_layout", **BOOK, layout=layout)
    rows = load_workbook(path)["Data"].row_dimensions
    assert [rows[row].hidden for row in (2, 3, 4)] == [False, True, False]
