"""The calculator stays within time and memory limits on hostile formulas."""

import re
import time
from collections.abc import Callable, Coroutine
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table

from excel_mcp.calc.parser import MAX_NESTING, parse
from excel_mcp.calc.values import UncalculableError, parse_number
from excel_mcp.calc.wildcard import Wildcard
from tests.conftest import ToolCall
from tests.test_calc import make_workbook, read_values

pytestmark = pytest.mark.anyio


def _regex(pattern: str) -> re.Pattern[str]:
    """The reference meaning of a wildcard pattern, as a regular expression."""
    out, index = [], 0
    while index < len(pattern):
        character = pattern[index]
        if character == "~" and index + 1 < len(pattern):
            index += 1
            out.append(re.escape(pattern[index]))
        else:
            out.append({"*": ".*", "?": "."}.get(character) or re.escape(character))
        index += 1
    return re.compile("".join(out), re.IGNORECASE | re.DOTALL)


@pytest.mark.parametrize("pattern", ["a*b", "*a?b*", "~*a", "a~", "?", "*", "", "A*B*C", "a*a*a"])
@pytest.mark.parametrize(
    "text", ["", "a", "ab", "AXB", "*a", "a~", "aab", "abcabc", "xaxbx", "aaa"]
)
def test_wildcards_agree_with_the_regular_expression_meaning(pattern: str, text: str) -> None:
    expected = _regex(pattern)
    assert Wildcard(pattern).fullmatch(text) == bool(expected.fullmatch(text))
    found = Wildcard(pattern).search(text, 0)
    match = expected.search(text)
    assert found == (match.start() if match else None)


def test_wildcards_match_in_linear_time() -> None:
    started = time.perf_counter()
    assert not Wildcard("a*" * 40 + "b").fullmatch("a" * 20_000)
    assert Wildcard("*" * 40 + "b").search("a" * 20_000, 0) is None
    assert time.perf_counter() - started < 2


async def test_wildcard_criteria_cannot_stall_a_read(call: ToolCall, files: Path) -> None:
    pattern = "a*" * 40 + "b"
    make_workbook(files / "calc.xlsx", {"A1": "a" * 5000, "B1": f'=COUNTIF(A1,"{pattern}")'})
    started = time.perf_counter()

    data = await read_values(call, "B1")

    assert data["values"] == [[0]]
    assert time.perf_counter() - started < 5


def test_deeply_nested_formulas_are_refused_when_parsed() -> None:
    assert parse("=" + "(" * MAX_NESTING + "1" + ")" * MAX_NESTING)
    for formula in ("=" + "(" * 200 + "1" + ")" * 200, "=" + "ABS(" * 100 + "1" + ")" * 100):
        with pytest.raises(UncalculableError, match="nested"):
            parse(formula)
    with pytest.raises(UncalculableError, match="nested"):
        parse("=" + "-" * 5000 + "1")
    with pytest.raises(UncalculableError, match="too long"):
        parse("=" + "1+" * 5000 + "1")


@pytest.mark.parametrize(
    "formula",
    [
        "=" + "(" * 3000 + "1" + ")" * 3000,
        "=" + "1+" * 2000 + "1",
        '=REPT("x",1000000000)',
        '=LEN(REPT("abcdefgh",5000))',
        '=LEN(SUBSTITUTE(REPT("a",30000),"a",REPT("b",30000)))',
        "=SEQUENCE(100000,100000)",
        "=SUM(SEQUENCE(100000)*SEQUENCE(1,100000))",
        "=SUM(VSTACK(SEQUENCE(100000),SEQUENCE(100000)))",
        "=COMBIN(1000000000,500000000)",
        "=PERMUT(1000000000,1000000000)",
        "=CUMIPMT(0.05,1000000000,100,1,999999999,0)",
        "=DDB(1000,1,1000000000,500000000)",
        "=UNICHAR(5000000)",
        "=DATE(99999999,1,1)",
        "=EDATE(1,1000000000)",
        "=EOMONTH(1,-1000000000)",
        "=WORKDAY(1,100000000)",
        "=2^1024",
        "=10^400*10^400",
        "=FACT(1E300)",
        "=ROUND(1E300,-1E9)",
        '=TEXT(1,REPT("0",30000))',
        '=REPT("x",30000)&REPT("y",30000)',
    ],
)
async def test_hostile_formulas_end_as_values_or_uncalculated(
    call: ToolCall, files: Path, formula: str
) -> None:
    make_workbook(files / "calc.xlsx", {"A1": formula})
    started = time.perf_counter()

    data = await read_values(call, "A1")

    assert time.perf_counter() - started < 10
    assert data["values"] in ([[]], [], [[None]]) or isinstance(
        data["values"][0][0], int | float | str
    )


async def test_text_longer_than_a_cell_is_a_value_error(call: ToolCall, files: Path) -> None:
    make_workbook(
        files / "calc.xlsx",
        {
            "A1": '=REPT("x",32768)',
            "A2": '=LEN(REPT("x",32767))',
            "A3": '=REPT("x",30000)&"yyyyyyyy"',
        },
    )

    data = await read_values(call, "A1:A3")

    assert data["values"] == [["#VALUE!"], [32767], ["x" * 30000 + "yyyyyyyy"]]


async def test_substitute_with_instance_enforces_cell_text_limit(
    call: ToolCall, files: Path
) -> None:
    make_workbook(files / "calc.xlsx", {"A1": 0})
    formulas = [
        '=SUBSTITUTE(REPT("a",32767),"a","bb",1)',
        '=SUBSTITUTE(REPT("a",32767),"a",REPT("b",32767),1)',
        '=LEN(SUBSTITUTE(REPT("a",32766),"a","bb",1))',
        '=LEN(SUBSTITUTE(REPT("a",32767),"a","b",1))',
        '=LEN(SUBSTITUTE(REPT("a",32767),"b","ccc",1))',
        '=LEN(SUBSTITUTE("a"&REPT("b",32766),"a","ccc",2))',
    ]
    await call("write_range", path="calc.xlsx", sheet="Data", at="A1", rows=[[f] for f in formulas])

    data = await read_values(call, "A1:A6")

    assert data["values"] == [["#VALUE!"], ["#VALUE!"], [32767], [32767], [32767], [32767]]


async def test_valuetotext_and_arraytotext_enforce_cell_text_limit(
    call: ToolCall, files: Path
) -> None:
    make_workbook(files / "calc.xlsx", {"B1": '=REPT("a",32766)'})
    formulas = [
        '=VALUETOTEXT(REPT("a",32766),1)',
        '=VALUETOTEXT(REPT("a",32767),1)',
        '=VALUETOTEXT(REPT("""",16383),1)',
        '=LEN(VALUETOTEXT(REPT("a",32765),1))',
        '=LEN(VALUETOTEXT(REPT("""",16382)&"a",1))',
        '=LEN(VALUETOTEXT(REPT("a",32767),0))',
        "=ARRAYTOTEXT(B1:B1,1)",
        '=ARRAYTOTEXT(VSTACK(REPT("a",20000),REPT("b",12766)),0)',
    ]
    await call("write_range", path="calc.xlsx", sheet="Data", at="A1", rows=[[f] for f in formulas])

    data = await read_values(call, "A1:A8")

    assert data["values"] == [
        ["#CALC!"],
        ["#CALC!"],
        ["#CALC!"],
        [32767],
        [32767],
        [32767],
        ["#CALC!"],
        ["#CALC!"],
    ]


async def test_tables_spills_and_indirect_stay_within_limits(call: ToolCall, files: Path) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet.append(["Units", "Price"])
    for number in range(1, 50):
        sheet.append([number, number * 2])
    sheet.add_table(Table(displayName="Sales", ref="A1:B50"))
    sheet["D1"] = ArrayFormula("D1", "=_xlfn.SEQUENCE(1000000)")
    sheet["D2"] = ArrayFormula("D2", "=_xlfn.ANCHORARRAY(D2)")
    formulas = [
        '=SUM(INDIRECT("A1:XFD1048576"))',
        '=SUM(INDIRECT("R1C1:R1048576C16384",FALSE))',
        '=SUM(INDIRECT("1:1048576"))',
        '=SUM(INDIRECT("Sales[Units]"))',
        "=SUM(_xlfn.ANCHORARRAY(D1))",
        "=SUM(_xlfn.ANCHORARRAY(D2))",
        "=SUM(Sales[Units]*Sales[Price]*Sales[Units])",
    ]
    for number, formula in enumerate(formulas, start=1):
        sheet.cell(row=number, column=6, value=formula)
    workbook.save(files / "calc.xlsx")
    started = time.perf_counter()

    data = await read_values(call, "F1:F7")

    assert time.perf_counter() - started < 10
    assert data["values"][3] == [1225]
    assert set(data["uncalculated"]) >= {"F1", "F2", "F3", "F5", "F6"}


async def test_the_longest_formula_chains_excel_accepts_calculate(
    call: ToolCall, call_error: Callable[..., Coroutine[Any, Any, str]], files: Path
) -> None:
    make_workbook(files / "calc.xlsx", {"A1": 1})
    chains = [
        "=" + "+".join(["A1"] * 2048),  # the most references Excel calculates
        "=" + "+".join(["1"] * 4096),  # 8,192 characters, Excel's limit
        "=" + "-".join(["A1"] * 2048),
        "=" + "&".join(["A1"] * 2048),
        "=" + "^".join(["A1"] * 2048),
        "=1" + "%" * 8000,
    ]
    await call("write_range", path="calc.xlsx", sheet="Data", at="B1", rows=[[c] for c in chains])

    data = await read_values(call, "B1:B6")

    assert data["values"][:5] == [[2048], [4096], [-2046], ["1" * 2048], [1]]
    assert "nested more than 64 levels" in data["uncalculated"]["B6"]
    traced = await call(
        "trace_formula", path="calc.xlsx", sheet="Data", range="B1", direction="precedents"
    )
    assert traced["cells"] == {"Data": ["A1"]}
    traced = await call(
        "trace_formula",
        path="calc.xlsx",
        sheet="Data",
        range="A1",
        direction="dependents",
        all_levels=True,
    )
    assert traced["cells"] == {"Data": ["B1", "B3:B5"]}
    seek = await call(
        "goal_seek", path="calc.xlsx", sheet="Data", cell="B1", target=4096, changing_cell="A1"
    )
    assert seek["converged"] and seek["value"] == pytest.approx(2)
    steps = await call(
        "trace_formula", path="calc.xlsx", sheet="Data", range="B2", direction="evaluate"
    )
    assert steps["steps"][-1] == {"expr": "+".join(["1"] * 4096), "value": "4096"}
    message = await call_error(
        "trace_formula", path="calc.xlsx", sheet="Data", range="B6", direction="evaluate"
    )
    assert "nested more than 64 levels" in message


@pytest.mark.parametrize("text", ["Jan 5", "5 jan", "1/2", "24-1-1", "2024-02-30"])
def test_text_excel_may_read_as_a_date_is_uncalculable(text: str) -> None:
    with pytest.raises(UncalculableError, match="date"):
        parse_number(text)


@pytest.mark.parametrize("text", ["5pmx", "5PM", "5 ax", "5 apples", "abc"])
def test_other_text_is_not_a_number(text: str) -> None:
    assert parse_number(text) is None


@pytest.mark.parametrize(
    "text",
    [
        *("22-MAY-2011", "10-Dec-26", "5-JUL", "Dec-2026", "Dec-26", "10/Dec/2026", "10-dec/2026"),
        *("1-September-2026", "1-Sept-2026", "2026-Dec-10", " 10 - Dec - 2026 "),
        *("10-Dec-2026 14:30", "14:30 10-Dec-2026", "31-Feb-2026", "10-Janu", "Decem-2026"),
    ],
)
def test_month_names_joined_by_a_dash_or_slash_may_be_a_date(text: str) -> None:
    with pytest.raises(UncalculableError, match="date"):
        parse_number(text)


@pytest.mark.parametrize(
    "text",
    [
        *("3-marketing", "12-decimal", "5-marble", "1/mayor", "2-Septic", "May", "Jan-Erik"),
        *("10-DEC-A", "22-MAR-001", "A10-DEC-26", "5-May Smith", "10-Dec-2026일", "10-Dec-1850"),
        *("10-Ja", "10-Jul.", "10-Mayy", "DEC-123A", "MAR-1234P", "3P10-DEC"),
    ],
)
def test_words_and_codes_with_a_month_in_them_are_not_dates(text: str) -> None:
    assert parse_number(text) is None


async def test_formulas_on_a_date_with_a_month_name_are_left_uncalculated(
    call: ToolCall, files: Path
) -> None:
    make_workbook(
        files / "calc.xlsx",
        {
            "A1": 46054,
            "A2": "3-marketing",
            "B1": '=DATEVALUE("22-MAY-2011")',
            "B2": '=IFERROR(DATEVALUE("22-MAY-2011"),"no date")',
            "B3": '=SUMIF(A1:A2,">=1-Feb-2026",A1:A2)',
            "B4": '=COUNTIF(A1:A2,"3-marketing")',
        },
    )

    data = await read_values(call, "B1:B4")

    assert data["values"] == [[], [], [], [1]]
    assert data["uncalculated"] == dict.fromkeys(
        ["B1", "B2", "B3"], "text that Excel may read as a date"
    )
