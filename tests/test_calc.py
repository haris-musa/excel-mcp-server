"""The formula calculator behind read_range, and the function prefixes written to files."""

import datetime as dt
from pathlib import Path
from typing import Any
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName

from excel_mcp.calc.engine import Engine
from excel_mcp.xlfn import add_prefixes, display_formula
from tests.conftest import ToolCall
from tests.package_support import read_parts, write_parts

pytestmark = pytest.mark.anyio


def make_workbook(path: Path, cells: dict[str, int | str]) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    for ref, value in cells.items():
        sheet[ref] = value
    workbook.save(path)


async def read_values(call: ToolCall, ref: str) -> dict[str, Any]:
    return await call("read_range", path="calc.xlsx", sheet="Data", range=ref)


async def test_formulas_without_a_stored_result_are_calculated(call: ToolCall, files: Path) -> None:
    make_workbook(
        files / "calc.xlsx",
        {"A1": 10, "A2": 20, "B1": "=SUM(A1:A2)", "B2": "=B1*2", "B3": '=IF(B2>50,"big","small")'},
    )

    data = await read_values(call, "A1:B3")

    assert data["values"] == [[10, 30], [20, 60], [None, "big"]]
    assert "uncalculated" not in data


async def test_stored_results_are_kept(call: ToolCall, files: Path) -> None:
    source = files / "calc.xlsx"
    make_workbook(source, {"A1": 1, "B1": "=A1+1"})
    parts = read_parts(source)
    sheet = parts["xl/worksheets/sheet1.xml"]
    assert b"<v></v>" in sheet or b"<v />" in sheet
    parts["xl/worksheets/sheet1.xml"] = sheet.replace(b"<v></v>", b"<v>99</v>").replace(
        b"<v />", b"<v>99</v>"
    )
    write_parts(source, parts)

    data = await read_values(call, "B1")

    assert data["values"] == [[99]]


async def test_unsupported_functions_are_listed_not_guessed(call: ToolCall, files: Path) -> None:
    make_workbook(files / "calc.xlsx", {"A1": 1, "B1": "=FOO(A1)", "B2": "=RAND()", "B3": "=A1+1"})

    data = await read_values(call, "B1:B3")

    assert data["values"] == [[], [], [2]]
    assert data["uncalculated"] == {"B1": "FOO", "B2": "RAND"}


async def test_blocked_functions_are_never_calculated(call: ToolCall, files: Path) -> None:
    make_workbook(
        files / "calc.xlsx", {"B1": '=WEBSERVICE("http://example.com")', "B2": '=EXEC("calc.exe")'}
    )

    data = await read_values(call, "B1:B2")

    assert data["values"] == []
    assert set(data["uncalculated"]) == {"B1", "B2"}


async def test_circular_references_are_uncalculated(call: ToolCall, files: Path) -> None:
    make_workbook(files / "calc.xlsx", {"A1": "=B1", "B1": "=A1"})

    data = await read_values(call, "A1:B1")

    assert data["values"] == []
    assert data["uncalculated"] == {"A1": "circular reference", "B1": "circular reference"}


async def test_long_dependency_chains(call: ToolCall, files: Path) -> None:
    cells: dict[str, int | str] = {"A1": 1}
    cells.update({f"A{row}": f"=A{row - 1}+1" for row in range(2, 301)})
    make_workbook(files / "calc.xlsx", cells)

    data = await read_values(call, "A300")

    assert data["values"] == [[300]]


async def test_work_is_bounded(call: ToolCall, files: Path) -> None:
    make_workbook(files / "calc.xlsx", {"A1": "=SUMPRODUCT(B2:Z1048576,B2:Z1048576)"})

    data = await read_values(call, "A1")

    assert data["values"] == []
    assert data["uncalculated"] == {"A1": "too much to calculate"}


async def test_references_past_the_edge_of_the_sheet_are_names(call: ToolCall, files: Path) -> None:
    make_workbook(files / "calc.xlsx", {"A1": "=XFE1", "A2": "=SUM(B2:B1048577)"})

    data = await read_values(call, "A1:A2")

    assert data["values"] == [["#NAME?"]]
    assert data["uncalculated"] == {"A2": "range between names or sheets"}


async def test_dates_come_back_as_dates(call: ToolCall, files: Path) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet["A1"] = "=DATE(2024,2,29)+1"
    sheet["A1"].number_format = "yyyy-mm-dd"
    workbook.save(files / "calc.xlsx")

    data = await read_values(call, "A1")

    assert data["values"] == [["2024-03-01"]]


async def test_errors_are_values(call: ToolCall, files: Path) -> None:
    make_workbook(files / "calc.xlsx", {"A1": "=1/0", "A2": '=IFERROR(A1,"x")'})

    data = await read_values(call, "A1:A2")

    assert data["values"] == [["#DIV/0!"], ["x"]]


async def test_other_sheets_and_names(call: ToolCall, files: Path) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    other = workbook.create_sheet("My Sheet")
    other["A1"] = 5
    other["A2"] = 6
    sheet["A1"] = "=SUM('My Sheet'!A1:A2)*Rate"
    workbook.defined_names["Rate"] = DefinedName("Rate", attr_text="'My Sheet'!$A$1")
    workbook.save(files / "calc.xlsx")

    data = await read_values(call, "A1")

    assert data["values"] == [[55]]


async def test_written_formulas_get_storage_prefixes(call: ToolCall, sample: Path) -> None:
    await call(
        "write_range",
        path="sales.xlsx",
        sheet="Report",
        at="A1",
        rows=[['=IFS(Data!C2>5,"a",TRUE,"b")', "=SORT(Data!C2:C5)"], ["=SUM(Data!C2:C5)"]],
    )

    sheet = load_workbook(sample)["Report"]
    assert sheet["A1"].value == '=_xlfn.IFS(Data!C2>5,"a",TRUE,"b")'
    assert sheet["B1"].value.text == "=_xlfn._xlws.SORT(Data!C2:C5)"
    assert sheet["A2"].value == "=SUM(Data!C2:C5)"
    data = await call("read_range", path="sales.xlsx", sheet="Report")
    assert data["values"] == [["a", 3], [25, 5], [None, 7], [None, 10]]


async def test_the_newest_functions_are_stored_with_a_prefix_and_read_without(
    call: ToolCall, sample: Path
) -> None:
    formulas = [
        "=GROUPBY(Data!A2:A5,Data!C2:C5,LAMBDA(x,SUM(x)))",
        "=PIVOTBY(Data!A2:A5,Data!B2:B5,Data!C2:C5,LAMBDA(x,SUM(x)))",
        "=PERCENTOF(Data!C2:C3,Data!C2:C5)",
        "=TRIMRANGE(Data!A1:C9)",
        '=REGEXTEST(Data!A2,"[a-z]")',
        '=REGEXEXTRACT(Data!A2,"[a-z]+")',
        '=REGEXREPLACE(Data!A2,"[a-z]","-")',
    ]
    rows = [[formula] for formula in formulas]
    await call("write_range", path="sales.xlsx", sheet="Report", at="A1", rows=rows)

    sheet = load_workbook(sample)["Report"]
    for row, formula in enumerate(formulas, start=1):
        assert str(sheet.cell(row, 1).value).startswith(f"=_xlfn.{formula[1:].partition('(')[0]}(")
    data = await call("read_range", path="sales.xlsx", sheet="Report", mode="formulas")
    assert data["values"] == rows


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=IFS(A1,1)", "=_xlfn.IFS(A1,1)"),
        ("=_xlfn.IFS(A1,1)", "=_xlfn.IFS(A1,1)"),
        ('=TEXTJOIN(",",TRUE,"IFS(")', '=_xlfn.TEXTJOIN(",",TRUE,"IFS(")'),
        ("=STDEV.S(A1:A3)+STDEV(A1:A3)", "=_xlfn.STDEV.S(A1:A3)+STDEV(A1:A3)"),
        ("=SUM(A1)", "=SUM(A1)"),
        # As Excel itself stores the formulas (Formula2 saved to a file).
        (
            "=MAP(A1:A5,LAMBDA(x,x*2))",
            "=_xlfn.MAP(A1:A5,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2))",
        ),
        (
            "=BYROW(A1:B5,LAMBDA(r,SUM(r)))",
            "=_xlfn.BYROW(A1:B5,_xlfn.LAMBDA(_xlpm.r,SUM(_xlpm.r)))",
        ),
        (
            "=REDUCE(0,A1:A5,LAMBDA(a,b,a+b))",
            "=_xlfn.REDUCE(0,A1:A5,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))",
        ),
        ("=LAMBDA(x,ISOMITTED(x))(1)", "=_xlfn.LAMBDA(_xlpm.x,_xlfn.ISOMITTED(_xlpm.x))(1)"),
        (
            "=BYCOL(A1:B5,LAMBDA(c,SUM(c)))",
            "=_xlfn.BYCOL(A1:B5,_xlfn.LAMBDA(_xlpm.c,SUM(_xlpm.c)))",
        ),
        ("=VALUETOTEXT(A1)", "=_xlfn.VALUETOTEXT(A1)"),
        ("=ARRAYTOTEXT(A1:B2)", "=_xlfn.ARRAYTOTEXT(A1:B2)"),
    ],
)
def test_add_prefixes(formula: str, expected: str) -> None:
    assert add_prefixes(formula) == expected


async def test_today_and_now(call: ToolCall, files: Path) -> None:
    make_workbook(files / "calc.xlsx", {"A1": "=TODAY()", "A2": "=INT(NOW())"})

    data = await read_values(call, "A1:A2")

    today = (dt.date.today() - dt.date(1899, 12, 30)).days
    assert data["values"] == [[today], [today]]


async def test_running_balance_of_2000_rows(call: ToolCall, files: Path) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    for row in range(1, 2001):
        sheet.cell(row, 1, row % 7 + 1)
        sheet.cell(row, 2, "=A1" if row == 1 else f"=B{row - 1}+A{row}")
    workbook.save(files / "calc.xlsx")

    data = await read_values(call, "B2000")

    assert data["values"] == [[sum(row % 7 + 1 for row in range(1, 2001))]]


async def test_amortization_schedule_read_from_its_last_row(call: ToolCall, files: Path) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet["A1"], sheet["A2"], sheet["A3"] = 250000, 0.065, 360
    for month in range(1, 361):
        row = month + 4
        sheet[f"A{row}"] = month
        sheet[f"B{row}"] = "=$A$1" if month == 1 else f"=F{row - 1}"
        sheet[f"D{row}"] = f"=-IPMT($A$2/12,A{row},$A$3,$A$1)"
        sheet[f"E{row}"] = f"=-PPMT($A$2/12,A{row},$A$3,$A$1)"
        sheet[f"F{row}"] = f"=B{row}-E{row}"
    workbook.save(files / "calc.xlsx")

    data = await read_values(call, "F364")

    assert abs(data["values"][0][0]) < 1e-6


async def test_formulas_are_shown_as_typed(call: ToolCall, files: Path) -> None:
    make_workbook(files / "calc.xlsx", {"A1": 3, "A2": 1, "A3": 2})
    typed = {
        "C1": "=SORT(A1:A3)",
        "D1": "=LET(x,A1,x*2)",
        "E1": "=SUM(C1#)",
        "F1": "=IFS(A1>1,1)",
    }
    for cell, formula in typed.items():
        await call("write_range", path="calc.xlsx", sheet="Data", at=cell, rows=[[formula]])
    await call("set_defined_name", path="calc.xlsx", name="Total", refers_to="=SUM(C1#)")

    shown = await call("read_range", path="calc.xlsx", sheet="Data", range="C1:F1", mode="formulas")
    found = await call("find_cells", path="calc.xlsx", query="SORT", mode="formulas")
    names = (await call("describe_workbook", path="calc.xlsx"))["defined_names"]

    assert shown["values"] == [list(typed.values())]
    assert found["matches"] == {"Data": {"C1": "=SORT(A1:A3)"}}
    assert names[0]["refers_to"] == "SUM(C1#)"
    with ZipFile(files / "calc.xlsx") as archive:
        stored = archive.read("xl/worksheets/sheet1.xml").decode()
    assert "_xlfn._xlws.SORT(A1:A3)" in stored
    assert "_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)" in stored
    assert "_xlfn.ANCHORARRAY(C1)" in stored


async def test_text_starting_with_equals_is_not_a_formula_error(
    call: ToolCall, files: Path
) -> None:
    make_workbook(files / "calc.xlsx", {"A1": "=== header ==="})

    data = await call("read_range", path="calc.xlsx", sheet="Data", mode="formulas")

    assert data["values"] == [["=== header ==="]]


async def test_hyperlink_is_its_friendly_name_or_its_link(call: ToolCall, files: Path) -> None:
    """Results as Excel gives them; the formulas are stored as a file from Excel has them."""
    formulas = {
        "B1": '=HYPERLINK("http://a.test","Go")',
        "B2": '=HYPERLINK("http://a.test")',
        "B3": '=HYPERLINK("http://a.test",5)',
        "B4": '=HYPERLINK("http://a.test",A5)',
        "B5": "=HYPERLINK(A5)",
        "B6": "=HYPERLINK(5)",
        "B7": '=HYPERLINK("a",A1)',
        "B8": '=HYPERLINK("a",1/0)',
    }
    make_workbook(files / "calc.xlsx", {"A1": "text", **formulas})

    data = await read_values(call, "B1:B8")

    assert data["values"] == [
        ["Go"],
        ["http://a.test"],
        [5],
        [0],
        [""],
        ["5"],
        ["text"],
        ["#DIV/0!"],
    ]


async def test_exp_of_a_huge_number_is_a_num_error(call: ToolCall, files: Path) -> None:
    make_workbook(files / "calc.xlsx", {"B1": "=EXP(1000)", "B2": "=EXP(0)"})

    data = await read_values(call, "B1:B2")

    assert data["values"] == [["#NUM!"], [1]]


async def test_whole_number_cells_calculate_as_doubles(call: ToolCall, files: Path) -> None:
    chain = "^".join(["A1"] * 20)
    make_workbook(
        files / "calc.xlsx",
        {"A1": 3, "A2": 10**30, "B1": f"={chain}", "B2": "=A1^A1^A1", "B3": "=MOD(A2,7)"},
    )

    data = await read_values(call, "B1:B3")

    assert data["values"] == [["#NUM!"], [19683], ["#NUM!"]]
    assert "uncalculated" not in data


async def test_a_whole_number_cell_beyond_a_double_is_uncalculated(
    call: ToolCall, files: Path
) -> None:
    source = files / "calc.xlsx"
    make_workbook(source, {"A1": 12345, "B1": "=A1+1"})
    parts = read_parts(source)
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(
        b"<v>12345</v>", b"<v>1" + b"0" * 400 + b"</v>"
    )
    write_parts(source, parts)

    data = await read_values(call, "B1")

    assert list(data["uncalculated"]) == ["B1"]


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=" + "^".join(["3"] * 20), "#NUM!"),
        ("=POWER(-1,1E15)", "#NUM!"),
        ("=POWER(-1,4294967294)", 1),
        ("=COMBIN(1030,515)", "#NUM!"),
        ("=COMBIN(1E10,1)", "#NUM!"),
        ("=PERMUT(100000,70)", "#NUM!"),
        ("=MOD(1E14,3)", "#NUM!"),
        ("=MOD(1E12,3)", 1),
        ("=QUOTIENT(1E300,1E-300)", "#NUM!"),
        ("=GCD(1E16,2)", "#NUM!"),
        ("=LCM(1E15,11)", "#NUM!"),
        ("=LCM(1E15,7)", 7e15),
        ("=SINH(710)", "#NUM!"),
        ("=COSH(-710)", "#NUM!"),
        ("=SIN(2^27)", "#NUM!"),
        ("=CEILING(1E307,1E-10)", "#NUM!"),
        ("=ROUND(1E307,300)", 1e307),
    ],
)
async def test_overflow_gives_the_error_excel_gives(
    call: ToolCall, files: Path, formula: str, expected: object
) -> None:
    make_workbook(files / "calc.xlsx", {"B1": formula})

    data = await read_values(call, "B1")

    assert data["values"] == [[expected]]
    assert "uncalculated" not in data


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=FLOOR(0.3,0.1)", 0.3),
        ("=FLOOR(1.2,0.2)", 1.2),
        ("=CEILING(2.1,0.3)", 2.1),
        ("=_xlfn.FLOOR.MATH(0.3,0.1)", 0.3),
        ("=_xlfn.FLOOR.MATH(-0.3,0.1,1)", -0.3),
        ("=_xlfn.CEILING.MATH(0.07,0.01)", 0.07),
        ("=_xlfn.CEILING.MATH(-2.1,0.3,1)", -2.1),
        ("=_xlfn.FLOOR.PRECISE(0.3,0.1)", 0.3),
        ("=_xlfn.CEILING.PRECISE(2.7,0.3)", 2.7),
        ("=ISO.CEILING(4.2,0.3)", 4.2),
        ("=FLOOR(0.35,0.1)", 0.3),
        ("=CEILING(0.95,0.3)", 1.2),
    ],
)
async def test_a_number_already_on_a_multiple_stays_there(
    call: ToolCall, files: Path, formula: str, expected: float
) -> None:
    make_workbook(files / "calc.xlsx", {"B1": formula})

    data = await read_values(call, "B1")

    assert data["values"] == [[pytest.approx(expected, abs=1e-12)]]


async def test_financial_complex_and_div0_errors_do_not_crash_read_range(
    call: ToolCall, files: Path
) -> None:
    make_workbook(
        files / "calc.xlsx",
        {
            "A1": "=PV(-2,0.5,100)",
            "A2": "=MIRR({-100,-50,100},-1.2,0.1)",
            "A3": "=PV(-1,2,100,100)",
        },
    )

    data = await read_values(call, "A1:A3")

    assert data["values"] == [["#NUM!"], ["#NUM!"], ["#DIV/0!"]]
    assert "uncalculated" not in data


def test_functions_added_after_excel_2007_get_their_prefixes() -> None:
    assert add_prefixes("=ENCODEURL(A1)") == "=_xlfn.ENCODEURL(A1)"
    assert add_prefixes('=IMSEC("1+i")+IMTAN("i")') == '=_xlfn.IMSEC("1+i")+_xlfn.IMTAN("i")'
    assert add_prefixes("=FORECAST.ETS.STAT(A1:A5,B1:B5,1)") == (
        "=_xlfn.FORECAST.ETS.STAT(A1:A5,B1:B5,1)"
    )


@pytest.mark.parametrize(
    "formula",
    [
        "=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,10),1)",
        "=WORKDAY.INTL(DATE(2025,1,1),5,1)",
        "=ISO.CEILING(A1)",
        "=ECMA.CEILING(A1,2)",
    ],
)
def test_functions_excel_stores_without_a_prefix(formula: str) -> None:
    """Excel 16 saves these names bare, although it added them after 2007 (#465)."""
    assert add_prefixes(formula) == formula


@pytest.mark.parametrize(
    ("formula", "stored"),
    [
        # As Excel stores the formulas.
        ("=LET(a,A1,b,A3,SUM(a:b))", "=_xlfn.LET(_xlpm.a,A1,_xlpm.b,A3,SUM(_xlpm.a:_xlpm.b))"),
        ("=LET(a,A1,SUM(a:A3))", "=_xlfn.LET(_xlpm.a,A1,SUM(_xlpm.a:A3))"),
        ("=LET(b,A3,SUM(Data!A1:b))", "=_xlfn.LET(_xlpm.b,A3,SUM(Data!A1:_xlpm.b))"),
        (
            "=LET(a,A1,SUM(a:INDEX(A1:A3,2)))",
            "=_xlfn.LET(_xlpm.a,A1,SUM(_xlpm.a:INDEX(A1:A3,2)))",
        ),
        ("=LET(b,A3,SUM(INDEX(A:A,2):b))", "=_xlfn.LET(_xlpm.b,A3,SUM(INDEX(A:A,2):_xlpm.b))"),
        (
            "=MAP(A1:A3,LAMBDA(c,SUM(A1:c)))",
            "=_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.c,SUM(A1:_xlpm.c)))",
        ),
        (
            "=LET(a,A1,LET(b,A3,SUM(a:b)))",
            "=_xlfn.LET(_xlpm.a,A1,_xlfn.LET(_xlpm.b,A3,SUM(_xlpm.a:_xlpm.b)))",
        ),
        (
            "=SUM(XLOOKUP(1,A:A,B:B):XLOOKUP(3,A:A,B:B))",
            "=SUM(_xlfn.XLOOKUP(1,A:A,B:B):_xlfn.XLOOKUP(3,A:A,B:B))",
        ),
        # Only the names that are bound already: not in the value of the name itself.
        ("=LET(a,SUM(A:A),a)", "=_xlfn.LET(_xlpm.a,SUM(A:A),_xlpm.a)"),
        ("=LET(b,a,a,b,a+b)", "=_xlfn.LET(_xlpm.b,a,_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b)"),
        (
            "=LET(v,{1,2},last,A3,SUM(A1:last))",
            "=_xlfn.LET(_xlpm.v,{1,2},_xlpm.last,A3,SUM(A1:_xlpm.last))",
        ),
        ("=LET(a,A1,SUM(a:Data!A3))", "=_xlfn.LET(_xlpm.a,A1,SUM(_xlpm.a:Data!A3))"),
        # Functions keep their meaning, although a name is declared that is the same.
        (
            "=LET(index,2,SUM(A1:INDEX(A1:A3,index)))",
            "=_xlfn.LET(_xlpm.index,2,SUM(A1:INDEX(A1:A3,_xlpm.index)))",
        ),
        ("=LET(sum,2,SUM(A1:A3,sum))", "=_xlfn.LET(_xlpm.sum,2,SUM(A1:A3,_xlpm.sum))"),
        # Columns, although a name is declared that looks like one.
        ("=LET(a,A1,SUM($A:A))", "=_xlfn.LET(_xlpm.a,A1,SUM($A:A))"),
        ("=LET(a,A1,SUM(A:$A))", "=_xlfn.LET(_xlpm.a,A1,SUM(A:$A))"),
        ("=LET(a,A1,SUM(A:C))", "=_xlfn.LET(_xlpm.a,A1,SUM(A:C))"),
        ("=LET(b,A2,SUM(A:B))", "=_xlfn.LET(_xlpm.b,A2,SUM(A:B))"),
        ("=LET(a,A1,SUM(a:$B$3))", "=_xlfn.LET(_xlpm.a,A1,SUM(_xlpm.a:$B$3))"),
        # ZZZ is past the last column, so it is a name of the workbook.
        ("=LET(b,A3,SUM(zzz:b))", "=_xlfn.LET(_xlpm.b,A3,SUM(zzz:_xlpm.b))"),
        ("=LET(a,A1,SUM(Data!a:a))", "=_xlfn.LET(_xlpm.a,A1,SUM(Data!a:a))"),
        ("=LET(a,A1,SUM($a:$a))", "=_xlfn.LET(_xlpm.a,A1,SUM($a:$a))"),
        # Excel writes _xlfn.SINGLE() for "@", and reads both.
        ("=LET(r,A1:A3,@r)", "=_xlfn.LET(_xlpm.r,A1:A3,@_xlpm.r)"),
        ("=@UNIQUE(A1:A3)", "=@_xlfn.UNIQUE(A1:A3)"),
        ("=SUM(@SORT(A1:A3))", "=SUM(@_xlfn._xlws.SORT(A1:A3))"),
    ],
)
def test_names_and_functions_next_to_an_operator_are_prefixed(formula: str, stored: str) -> None:
    assert add_prefixes(formula) == stored
    assert add_prefixes(stored) == stored
    assert display_formula(stored) == formula


@pytest.mark.parametrize(
    ("formula", "stored"),
    [
        (
            "=_xlfn.LET(a,A1,b,A3,SUM(a:b))",
            "=_xlfn.LET(_xlpm.a,A1,_xlpm.b,A3,SUM(_xlpm.a:_xlpm.b))",
        ),
        ("=_xlfn.LET(_xlpm.a,A1,SUM(a:A3))", "=_xlfn.LET(_xlpm.a,A1,SUM(_xlpm.a:A3))"),
        (
            "=LET(single,LAMBDA(x,x),single(4))",
            "=_xlfn.LET(_xlpm.single,_xlfn.LAMBDA(_xlpm.x,_xlpm.x),_xlpm.single(4))",
        ),
    ],
)
def test_prefixes_are_completed_and_not_doubled(formula: str, stored: str) -> None:
    assert add_prefixes(formula) == stored


def test_single_is_only_what_excel_stores_for_an_at_sign_with_its_prefix() -> None:
    stored = "=SUM(_xlfn.SINGLE(A1:A3))"
    assert display_formula(stored) == stored
    assert add_prefixes(stored) == stored
    assert add_prefixes("=single(2,3)") == "=single(2,3)"  # a LAMBDA the workbook names


def test_sheet_names_keep_what_looks_like_a_prefix() -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Q_xlpm.Data"
    sheet["A1"], sheet["A2"] = 1, 2
    sheet["B1"] = "=SUM('Q_xlpm.Data'!A1:A2)"
    assert Engine(Workbook(), workbook).calculate(sheet, 1, 2) == 3
    assert display_formula("=SUM(Data:_xlpm.End!A1)") == "=SUM(Data:_xlpm.End!A1)"


def test_lambdas_called_by_the_name_a_let_gave_them_are_prefixed() -> None:
    assert add_prefixes("=LET(f,LAMBDA(x,x*2),f(5))") == (
        "=_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),_xlpm.f(5))"
    )
    assert (
        add_prefixes("=MAP(A1:A3,LAMBDA(x,x))") == "=_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.x,_xlpm.x))"
    )
