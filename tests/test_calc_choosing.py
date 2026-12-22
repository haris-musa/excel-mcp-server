"""IF, IFS, IFERROR, IFNA, SWITCH and CHOOSE where ranges and arrays decide what they return.

The expected values are what Excel (16.0 build 19127) shows for the same cells and formulas,
entered as array formulas unless a test says otherwise.
"""

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.dynamic import is_dynamic_array
from excel_mcp.calc.engine import Engine
from excel_mcp.calc.values import ExcelError
from excel_mcp.xlfn import add_prefixes

# As ordinary formulas, Excel reduces their ranges to one cell and shows another result.
NEED_ARRAYS = [
    "=SUM(IFERROR(A1:A5,0))",
    "=SUM(IFERROR(1/0,A1:A5))",
    "=SUM(IFERROR({1,2},0))",
    "=SUM(IFNA(A1:A5,0))",
    "=SUM(IF(A1:A5,1,0))",
    "=SUM(IFS(A1:A5,1))",
    "=SUM(IFS(A1>1,1,A1:A5,2))",
    "=SUM(SWITCH(A1:A5,1,2,3))",
    "=SUM(SWITCH(A1,A1:A5,2,3))",
    "=SUM(CHOOSE(A1:A5,1,2,3,4,5))",
    "=SUMPRODUCT(IFERROR(A1:A5,0))",
]
# Excel shows the same result for these either way.
ORDINARY = [
    "=SUM(IF(A1>1,A1:A5,B1:B5))",
    "=SUM(IFS(A1=1,A1:A5))",
    "=SUM(SWITCH(A1,1,A1:A5,B1:B5))",
    "=SUM(SWITCH(A1,9,A1,A1:A5))",
    "=SUM(CHOOSE(2,A1:A5,B1:B5))",
    "=SUM(IF({1;0},A1,B1))",
    "=SUM(IFS({1;0},A1,TRUE,B1))",
    "=SUM(SWITCH({1;2},1,A1,B1))",
]


def _workbook() -> tuple[Engine, Worksheet]:
    """A1:A5 holds 1 to 5, B1:B5 10 to 50, and C1:C5 7, #N/A, a blank cell, #DIV/0! and 9."""
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    for row, value in enumerate([7, "=NA()", None, "=1/0", 9], 1):
        sheet.append([row, row * 10, value])
    return Engine(Workbook(), workbook), sheet


def _shown(value: object) -> object:
    return value.code if isinstance(value, ExcelError) else value


def _array(formula: str) -> list[list[object]]:
    engine, sheet = _workbook()
    grid = engine.spill(sheet, 3, 5, add_prefixes(formula))
    return [[_shown(value) for value in row] for row in grid.rows]


def _ordinary(formula: str) -> object:
    engine, sheet = _workbook()
    sheet["E3"] = add_prefixes(formula)
    return _shown(engine.calculate(sheet, 3, 5))


@pytest.mark.parametrize("formula", NEED_ARRAYS)
def test_a_range_that_decides_needs_an_array_formula(formula: str) -> None:
    assert is_dynamic_array(formula, lambda name: None)


@pytest.mark.parametrize("formula", ORDINARY)
def test_a_range_that_is_passed_on_needs_no_array_formula(formula: str) -> None:
    assert not is_dynamic_array(formula, lambda name: None)


@pytest.mark.parametrize("name", ["IF", "IFS", "IFERROR", "IFNA", "SWITCH", "CHOOSE"])
def test_a_call_without_arguments_is_no_array(name: str) -> None:
    assert not is_dynamic_array(f"={name}()", lambda name: None)


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=SUM(IFERROR(C1:C5,0))", [[16]]),
        ("=SUM(IFERROR(1/0,A1:A5))", [[15]]),
        ("=SUM(IFERROR({1,2},0))", [[3]]),
        ("=IFERROR(C1:C5,A1:A5)", [[7], [2], [0], [4], [9]]),
        ("=IFNA(C1:C5,-1)", [[7], [-1], [0], ["#DIV/0!"], [9]]),
        ('=IFS(A1:A5>4,"a",A1:A5>2,"b",TRUE,"c")', [["c"], ["c"], ["b"], ["b"], ["a"]]),
        ('=IFS(A1:A5>2,"b")', [["#N/A"], ["#N/A"], ["b"], ["b"], ["b"]]),
        (
            '=SWITCH(A1:A5,1,"one",2,B1:B5,"more")',
            [["one"], [20], ["more"], ["more"], ["more"]],
        ),
        ("=SUM(SWITCH(A1,A1:A5,2,3))", [[14]]),
        ("=SUM(CHOOSE(A1:A5,1,2,3,4,5))", [[15]]),
        ("=CHOOSE({1,2},B1:B5,A1:A5)", [[10, 1], [20, 2], [30, 3], [40, 4], [50, 5]]),
        ("=SUM(IF(A1:A5,1,0))", [[5]]),
    ],
)
def test_a_range_or_array_decides_for_each_element(
    formula: str, expected: list[list[object]]
) -> None:
    assert _array(formula) == expected


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=CHOOSE({1,2},A1:A2,B1:B3)", [[1, 10], [2, 20], ["#N/A", 30]]),
        ("=IF({1,0},A1:A2,B1:B3)", [[1, 10], [2, 20], ["#N/A", 30]]),
        ("=CHOOSE({1,3},A1:A2,B1:B2)", [[1, "#VALUE!"], [2, "#VALUE!"]]),
        ('=IF({"x";1},5,6)', [["#VALUE!"], [5]]),
    ],
)
def test_an_error_stays_in_the_elements_it_belongs_to(
    formula: str, expected: list[list[object]]
) -> None:
    assert _array(formula) == expected


def test_a_blank_cell_chosen_into_an_array_is_zero() -> None:
    assert _array("=IF(A1:A3>0,C3:C5)") == [[0], ["#DIV/0!"], [9]]
    assert _array("=COUNT(IF(A1:A3>0,C1:C3))") == [[2]]


def test_one_cell_decides_once_in_an_array_formula() -> None:
    assert _array("=SUM(IF(A1>0,5,B1:B5*2))") == [[5]]
    assert _array("=IF(A1>0,5,B1:B5)") == [[5]]
    assert _array("=SUM(IFERROR(A1,B1:B5*2))") == [[1]]


def test_switch_takes_a_blank_cell_for_zero() -> None:
    assert _ordinary('=SWITCH(C3,"","empty",0,"zero")') == "zero"
    assert _array('=SWITCH(C1:C5,"","empty",0,"zero",7,"seven")') == [
        ["seven"],
        ["#N/A"],
        ["zero"],
        ["#DIV/0!"],
        ["#N/A"],
    ]


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=SUMPRODUCT(IFERROR(A1:A5,0))", 3),
        ("=SUMPRODUCT(IF(A1:A5>1,1,0))", 1),
        ("=SUMPRODUCT(CHOOSE(A1:A5,1,2,3,4,5))", 3),
        ("=SUM(IFERROR(1/0,A1:A5))", 3),
        ("=IFERROR(C2,{5})", 5),
    ],
)
def test_an_ordinary_formula_reduces_a_range_that_decides(formula: str, expected: object) -> None:
    """In row 3, where Excel takes the cell of that row even inside SUMPRODUCT."""
    assert _ordinary(formula) == expected


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=VLOOKUP(30,CHOOSE({1,2},B1:B5,A1:A5),2,FALSE)", 3),
        ("=VLOOKUP(30,IF({1,0},B1:B5,A1:A5),2,FALSE)", 3),
        ("=SUM(IFS({1;0},A1,TRUE,B1))", 11),
        ("=SUM(SWITCH({1;2},1,A1,B1))", 11),
    ],
)
def test_an_array_constant_decides_for_each_element_in_an_ordinary_formula(
    formula: str, expected: object
) -> None:
    assert _ordinary(formula) == expected
