"""Formulas over whole columns and rows, of which only the used part is read.

The expected values are what Excel gives for the same formulas entered as array formulas.
"""

from typing import Any

import pytest
from openpyxl import Workbook

from excel_mcp.calc.engine import Engine
from excel_mcp.calc.values import ExcelError, Scalar, UncalculableError
from excel_mcp.xlfn import add_prefixes

COLUMNS: dict[str, list[Any]] = {
    "A": [1, 2, None, 4, "t", 0],
    "C": [0, 1, 2, 3, 4, 5],
    "D": [7, 1, 5, 3, 8, 2],
    "E": [9, 7, 5, 3, 1, -1],
}


def calculate(formula: str) -> Scalar:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    for column, values in COLUMNS.items():
        for row, value in enumerate(values, 1):
            sheet[f"{column}{row}"] = value
    longer = workbook.create_sheet("O")
    for i in range(9):
        longer.cell(i + 1, 1, i * i + 1)
    workbook.create_sheet("O2")["A1"] = 5
    result = Engine(Workbook(), workbook).spill(sheet, 20, 11, add_prefixes(formula)).at(0, 0)
    return result.code if isinstance(result, ExcelError) else result


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ('=SUMPRODUCT(--(A:A=""))', 1048571),
        ("=SUMPRODUCT(--ISBLANK(A:A))", 1048571),
        ('=SUMPRODUCT((A:A="")*(C:C=""))', 1048570),
        ('=SUMPRODUCT(--(A:C=""))', 3145717),
        ("=COUNT(A:A+0)", 1048575),
        ("=COUNT(-A:A)", 1048575),
        ('=COUNT(1/(1:1=""))', 16380),
        ('=COUNTA(A:A&"")', 1048576),
        ('=AVERAGE(IF(A:A="",1,2))', 1.000004768371582),
        ("=AVERAGE(LEN(A:A))", 4.76837158203125e-06),
        ('=MAX(--(A:A=""))', 1),
        ('=LARGE(--(A:A=""),7)', 1),
        ("=SMALL(A:A+1,3)", "#VALUE!"),
        ('=AND(A:A="")', False),
        ('=ROWS(A:A="")', 1048576),
        ('=COLUMNS(1:1="")', 16384),
        ('=INDEX(A:A="",100)', True),
        ("=SUM(IF(ISNUMBER(A:A),A:A))", 7),
        ('=SUM(N(A:A=""))', 1048571),
        ('=XLOOKUP("t",A:A,C:C)', 4),
        ("=XLOOKUP(1,(A:A=4)*(C:C=3),C:C)", 3),
        ('=XLOOKUP(3,C:C,A:A,"n",0,2)', 4),
        ('=XLOOKUP(3,C:C,A:A,"n",0,-2)', "n"),
        ('=XLOOKUP(9,C:C,A:A,"n",1)', 0),
        ('=XMATCH(TRUE,A:A="",0,-1)', 1048576),
        ("=XMATCH(3,C:C,0,-1)", 4),
        ("=MATCH(5,D:D)", 6),
        ("=MATCH(2,1/(D:D>3))", 5),
        ('=MATCH(1,INDEX((A:A="t")*(C:C=4),0),0)', 5),
        ("=MATCH(3,E:E,-1)", 4),
        ("=LOOKUP(9E9,A:A)", 0),
        ('=LOOKUP(2,1/(A:A<>""),C:C)', 5),
        ('=LOOKUP(2,1/((A:A="t")*(C:C=4)),C:C)', 4),
        ("=LOOKUP(3,C:D)", 3),
        ('=LOOKUP(2,1/(1:1<>""),1:1)', 9),
        ("=VLOOKUP(5,D:E,2)", -1),
        ('=VLOOKUP("t4",CHOOSE({1,2},A:A&C:C,D:D),2,0)', 8),
        ("=LARGE((A:A>0)*C:C,1)", 4),
        ("=AVERAGE(--(A:A=4))", 9.5367431640625e-07),
        ('=TEXTJOIN(",",TRUE,IF(A:A>0,C:C,""))', "0,1,3,4"),
        ("=SUMPRODUCT(A:A,O!A:A)", 45),
        ("=CORREL(C:C,O!A:A)", 0.959883285288332),
        ("=SUMXMY2(C:C,O!A:A)", 670),
        ("=MEDIAN(IF(A:A>0,C:C))", 2),
        ("=AGGREGATE(14,6,C:C/(A:A>0),1)", 4),
        ("=SUM((A:A=C1:C3)*1)", "#N/A"),
        ("=COUNT(A:A+C1:C3)", 3),
        ("=SUMPRODUCT(A:A,C1:C6)", "#VALUE!"),
        ('=SUMPRODUCT((O2!A:A="")*1)', 1048575),
        ("=INDEX(O2!A:A,3)", 0),
        ("=SUM(TOCOL(A:A,3))", 7),
    ],
)
def test_the_unused_part_of_a_whole_column_counts(formula: str, expected: Scalar) -> None:
    assert calculate(formula) == (
        pytest.approx(expected, rel=1e-12) if isinstance(expected, float) else expected
    )


@pytest.mark.parametrize(
    "formula",
    [
        '=MEDIAN(--(A:A=""))',
        "=XOR(A:A=4)",
        '=TEXTJOIN(",",FALSE,A:A&"")',
        '=MATCH("zzz",A:A&"")',
        "=SUM(IF(ISNUMBER(A:A),0,0.1))",
        "=ROWS(TRANSPOSE(A:A))",
        '=SUM(MAP(A:A,LAMBDA(x,IF(x="",1,0))))',
        "=ROWS(VSTACK(A:A,C:C))",
        '=SUMPRODUCT((A:A="")*(1:1=""))',
    ],
)
def test_a_result_that_needs_every_line_is_refused(formula: str) -> None:
    with pytest.raises(UncalculableError, match="whole"):
        calculate(formula)


def test_an_ordinary_formula_takes_its_own_row_from_a_column_with_one_used_cell() -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    workbook.create_sheet("O2")["A1"] = 5
    sheet["B3"] = "=O2!A:A+1"
    assert Engine(Workbook(), workbook).calculate(sheet, 3, 2) == 1


@pytest.mark.parametrize(
    ("formula", "expected"),
    [("=MATCH(1,1,0)", "#N/A"), ('=MATCH("a","a",0)', "#VALUE!"), ("=ROWS(A1:A3+1)", 3)],
)
def test_arguments_that_must_be_arrays(formula: str, expected: Scalar) -> None:
    assert calculate(formula) == expected
