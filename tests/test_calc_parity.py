"""Calculator behaviour pinned from what Microsoft Excel 16 returned (see formula_golden.json)."""

from collections.abc import Mapping
from typing import Any

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.filters import FilterColumn, Filters
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.calc.engine import Engine
from excel_mcp.calc.values import ExcelError, UncalculableError
from excel_mcp.xlfn import add_prefixes


def calculate(
    formula: str,
    cells: Mapping[str, Any] | None = None,
    hidden: tuple[int, ...] = (),
    filtered: bool = False,
) -> Any:
    workbook = Workbook()
    sheet: Worksheet = workbook.active  # pyright: ignore[reportAssignmentType]
    for ref, value in (cells or {}).items():
        sheet[ref] = value
    for row in hidden:
        sheet.row_dimensions[row].hidden = True
    if filtered:
        sheet.auto_filter.ref = "A1:A8"
        sheet.auto_filter.filterColumn.append(FilterColumn(colId=0, filters=Filters(filter=["1"])))
    sheet["Z100"] = add_prefixes(formula)
    value = Engine(Workbook(), workbook).calculate(sheet, 100, 26)
    return value.code if isinstance(value, ExcelError) else value


def test_literals_keep_their_first_15_digits() -> None:
    assert calculate("=GCD(9007199254740993,3)") == 3
    assert calculate('=GCD(VALUE("9007199254740993"),3)') == 3
    assert calculate("=0.99999999999999999*1E15") == 999999999999999
    assert calculate("=1234567890123456.7*10") == 1.23456789012345e16


def test_a_cell_keeps_every_digit_it_holds() -> None:
    assert calculate("=A1-0.123456789012346", {"A1": 0.12345678901234568}) != 0


def test_multiplication_flushes_denormals_and_addition_keeps_them() -> None:
    assert calculate("=2.5E-308*0.5") == 0
    assert calculate("=3E-308-2.5E-308") == 3e-308 - 2.5e-308
    assert calculate("=-0") == 0 and str(calculate("=-0")) == "0.0"
    assert calculate("=EXP(-720)") > 0 and calculate("=EXP(-720)*1") == 0


def test_text_of_a_number_rounds_to_15_digits() -> None:
    assert calculate('="x"&((1000000000000000+234567890123456)*100)') == "x123456789012346000"


def test_approximate_search_runs_excels_bisection_on_unsorted_data() -> None:
    assert calculate("=MATCH(4,{1,2,4,1,7,1,4,1},1)") == 7
    assert calculate("=MATCH(5,{6,4,8,1,8},-1)") == 1
    assert calculate("=XMATCH(4,{5,4,3,4,2,5,9},0,2)") == 2
    assert calculate('=MATCH(3,{"e",3,"c","e",1},1)') == 5
    assert calculate("=VLOOKUP(9,{3;7;1;2;9;2;6},1,TRUE)") == 6


def test_a_blank_key_and_whole_column_sizes() -> None:
    assert calculate("=MATCH(B1,A1:A3,0)", {"A1": 0, "A3": 5}) == 1
    assert calculate("=MATCH(B1,A1:A3,0)", {"A1": 4, "A3": 5}) == "#N/A"
    assert calculate("=ROWS(A:A)") == 1048576
    assert calculate("=COLUMNS(1:1)") == 16384
    assert calculate("=INDEX(A:A,2000)", {"A1": 1}) == 0
    assert calculate("=SUM(5:2)", {"A2": 10, "A3": 20, "A5": 30}) == 60
    assert calculate("=SUM(C:A)", {"A1": 10, "B1": 20, "C1": 30}) == 60
    assert calculate("=ROWS(5:2)") == 4
    assert calculate("=COLUMNS(C:A)") == 3
    assert calculate("=ROW(5:2)") == 2
    assert calculate("=COLUMN(C:A)") == 1
    assert calculate('=SUM(INDIRECT("5:2"))', {"A2": 10, "A5": 30}) == 40
    assert calculate('=SUM(INDIRECT("C:A"))', {"A1": 10, "C1": 30}) == 40


def test_undefined_names_and_references() -> None:
    assert calculate("=ROWS(Orders)") == "#NAME?"
    assert calculate("=ISREF(A1:B2)") is True
    assert calculate("=ISREF(A1:B2*2)") is False
    assert calculate("=ISREF(INDEX(A1:C3,2,2))") is True
    assert calculate("=SUM(A1:A3 A2:B2)", {"A1": 1, "A2": 2, "A3": 4}) == 2
    assert (
        calculate("=ISREF(A1:A2 B1:B2)") == "#NULL!" or calculate("=SUM(A1:A2 B1:B2)") == "#NULL!"
    )


def test_subtotal_counts_manually_hidden_rows_but_not_filtered_ones() -> None:
    cells = {f"A{row}": row * 10 for row in range(1, 6)}
    assert calculate("=SUBTOTAL(9,A1:A5)", cells, hidden=(3,)) == 150
    assert calculate("=SUBTOTAL(109,A1:A5)", cells, hidden=(3,)) == 120
    assert calculate("=SUBTOTAL(9,A1:A5)", cells, hidden=(3,), filtered=True) == 120


def test_datedif_month_and_year_cycles() -> None:
    assert calculate('=DATEDIF(DATE(2024,1,31),DATE(2024,3,1),"MD")') == -1
    assert calculate('=DATEDIF(DATE(2023,12,25),DATE(2024,1,5),"MD")') == 11
    assert calculate('=DATEDIF(DATE(2020,3,1),DATE(2024,2,29),"YD")') == 365
    assert calculate('=DATEDIF(DATE(2024,1,1),DATE(2024,3,1),"X")') == "#NUM!"


@pytest.mark.parametrize(
    ("start", "end", "days", "year_days"),
    [
        # Each is Excel's own result. DAYS360 leaves an end date in February as it is.
        ("2024-02-29", "2025-02-28", 358, 360),
        ("2023-02-28", "2024-02-29", 359, 360),
        ("2023-02-28", "2023-02-28", -2, 0),
        # YEARFRAC leaves a 31st as it is after the end of February.
        ("2024-02-29", "2024-03-31", 30, 31),
        ("2023-02-28", "2023-12-31", 300, 301),
        # Not the last day of February, and a 31st after a 30th: the two agree.
        ("2024-02-28", "2024-03-31", 33, 33),
        ("2024-01-30", "2024-03-31", 60, 60),
        ("2024-01-31", "2024-02-29", 29, 29),
    ],
)
def test_30_360_from_the_end_of_february(start: str, end: str, days: int, year_days: int) -> None:
    assert calculate(f'=DAYS360("{start}","{end}")') == days
    assert calculate(f'=YEARFRAC("{start}","{end}")') == pytest.approx(year_days / 360, rel=1e-12)


def test_the_1900_calendar() -> None:
    assert [calculate(f"={f}(0)") for f in ("YEAR", "MONTH", "DAY", "WEEKDAY")] == [1900, 1, 0, 7]
    assert calculate("=DAY(60)") == 29 and calculate("=WEEKDAY(1)") == 1
    assert calculate("=YEAR(2958466)") == "#NUM!"


def test_text_formats() -> None:
    assert calculate('=TEXT(1234.5678,"0.0E+00")') == "1.2E+03"
    assert calculate('=TEXT(1234.5678,"# ?/?")') == "1234 4/7"
    assert calculate('=TEXT(0.5,"##0.0E+0")') == "500.0E-3"
    assert calculate('=TEXT(1234.5,"[Red]0")') == "1235"
    assert calculate('=TEXT(1234.5678,"#,##0.00")') == "1,234.57"
    assert calculate('=TEXT(1.5,"[h]:mm")') == "36:00"
    assert calculate('=TEXT(-1,"[<0]""neg""0;0")') == "neg1"
    assert calculate('=TEXT(1/3,"General")') == "0.333333333"
    assert calculate('=TEXT(0,"yyyy-mm-dd")') == "1900-01-00"


@pytest.mark.parametrize(
    ("value", "number_format", "expected"),
    [
        (-1234, "[$€-407]#,##0.00", "-€1,234.00"),
        (-1234, "#,##0.00 [$€-407]", "-1,234.00 €"),
        (-1234, "[$$-409]#,##0.00_);([$$-409]#,##0.00)", "($1,234.00)"),
        (45000, "yyyy[$€-409]", "2023€"),
        (5, "[$-x-sysdate]0", "5 January, 1900"),
        # A section that takes only negative numbers shows no minus sign.
        (-3, "[<0]0", "3"),
        (-3, "[<=0]0;0", "-3"),
        (-3, "[<-1]0.0;0", "3.0"),
        (-0.5, "[<-1]0;0.0", "0.5"),
        (-0.5, "[=-3]0;0.0", "-0.5"),
        (-3, "[>0]0;0", "3"),
        (-3, "[>1]0;0", "-3"),
        (-3, '0;[=-3]"b"0', "b3"),
        (-3, '[=1]0;"b"0;0', "b3"),
        (0, "0;[<0]0", "#VALUE!"),
        (-3, "[=0]0;0;@", "-3"),  # a section for text takes no numbers
        (3, "[<0]0;0;@", "3"),
        (3, "[>5]0;@", "#VALUE!"),
        (0.25, "h:mm;ggge", "6:00"),
        (-3, "[<-1]0;@", "-3"),
        (-3, "[<0]General", "-3"),
        (-3, "0;[<0];0.0", "3"),  # a condition alone is General
        (-3, "[>1]0;;@", "-"),
        (3, "[<0]", "#VALUE!"),
        (1.5, "# ?/? [$USD-409]", "1 1/2 USD"),
        (1.5, "0 0/0", "1 1/2"),
        (2.5, "[<0]0", "2.5"),
    ],
)
def test_text_places_the_sign_and_the_symbol(
    value: float, number_format: str, expected: str
) -> None:
    assert calculate(f'=TEXT({value},"{number_format.replace(chr(34), chr(34) * 2)}")') == expected


def test_sortby_sorts_columns_by_a_row() -> None:
    assert calculate('=TEXTJOIN(",",0,SORTBY({2,1;3,4},{2,1}))') == "1,2,4,3"
    assert calculate('=TEXTJOIN(",",0,SORTBY({2;1},5))') == "2,1"
    assert calculate("=SORTBY({2,1;3,4},{2,1},1,{1;2},1)") == "#VALUE!"
    assert calculate("=SORTBY({2;1},{1;2;3})") == "#VALUE!"


def test_a_sort_order_is_rounded_down() -> None:
    assert calculate('=TEXTJOIN(",",0,SORTBY({2;1;3},{2;1;3},-0.5))') == "3,2,1"
    assert calculate('=TEXTJOIN(",",0,SORT({2;1;3},1,1.5))') == "1,2,3"
    assert calculate("=SORT({2;1;3},1,-1.5)") == "#VALUE!"
    assert calculate("=SORT({2;1;3},1,0.5)") == "#VALUE!"


def test_text_of_text_reads_only_the_text_section() -> None:
    # Another language in a numeric section does not touch text.
    assert calculate('=TEXT("Cafe","[$$-es-CO]#,##0")') == "Cafe"
    assert calculate('=TEXT("Cafe","[$$-es-CO]#,##0;@"" kg""")') == "Cafe kg"
    assert calculate('=TEXT("Cafe","0;0;@"" kg""")') == "Cafe kg"


def test_mround_rounds_the_quotient_to_14_decimal_places() -> None:
    assert calculate("=MROUND(2.05,0.1)") == 2.1
    assert calculate("=MROUND(6.05,1.1)") == 6.6000000000000005
    assert calculate("=MROUND(8.25,1.1)") == 8.8
    assert calculate("=MROUND(-1.025,-0.05)") == -1.05
    assert calculate("=MROUND(0.2835,0.003)") == 0.28200000000000003
    assert calculate("=MROUND(10.885,0.07)") == 10.850000000000001
    assert calculate("=MROUND(12.565,0.07)") == 12.530000000000001
    assert calculate("=MROUND(0.00405,0.0001)") == 0.004
    assert calculate("=MROUND(A1,1)", {"A1": 1.4999999999999951}) == 2
    assert calculate("=MROUND(A1,1)", {"A1": 1.499999999999995}) == 1


def test_take_keeps_all_rows_when_the_row_count_is_omitted() -> None:
    cells = {"A1": 1, "B1": 2, "C1": 3, "A2": 4, "B2": 5, "C2": 6, "A3": 7, "B3": 8, "C3": 9}
    assert calculate("=SUM(TAKE({1,2,3;4,5,6;7,8,9},,2))") == 27
    assert calculate("=SUM(TAKE(A1:C3,,2))", cells) == 27
    assert calculate("=ROWS(TAKE(A1:C3,,2))", cells) == 3
    assert calculate("=COLUMNS(TAKE(A1:C3,,2))", cells) == 2
    assert calculate("=SUM(TAKE({1,2,3;4,5,6;7,8,9},,-1))") == 18
    assert calculate("=SUM(TAKE({1,2,3;4,5,6;7,8,9},2,))") == 21
    assert calculate("=TAKE({1,2,3;4,5,6;7,8,9},0,2)") == "#CALC!"
    assert calculate("=TAKE({1,2,3;4,5,6;7,8,9},,0)") == "#CALC!"
    assert calculate("=TAKE(A1:C3,2,0)", cells) == "#CALC!"
    assert calculate("=TAKE(A1:C3,0.5,2)", cells) == "#CALC!"
    assert calculate("=TAKE(A1:C3,E1,2)", cells) == "#CALC!"


def test_sort_defaults_omitted_index_and_order_to_one() -> None:
    # Excel presumes sort_index 1 and ascending order when either is omitted,
    # so the descending form leaves the index empty between the commas.
    assert calculate('=TEXTJOIN(",",TRUE,SORT({3;1;2},,-1))') == "3,2,1"
    assert calculate('=TEXTJOIN(",",TRUE,SORT({3,1,2},1,,TRUE))') == "1,2,3"
    assert calculate('=TEXTJOIN(",",TRUE,SORT({3,1,2},,1,TRUE))') == "1,2,3"
    assert calculate('=TEXTJOIN(",",TRUE,SORT({3,1,2},,,TRUE))') == "1,2,3"
    # Only an omission defaults. An explicit 0, empty or blank text, and a
    # blank cell (which reads as 0) are all values Excel rejects here.
    for given in ("0", '""', '" "', "E1"):
        assert calculate(f"=SORT({{3;1;2}},{given},-1)") == "#VALUE!"
        assert calculate(f"=SORT({{3;1;2}},1,{given})") == "#VALUE!"
    assert calculate("=SORT({3;1;2},E1,-1)", {"E1": 0}) == "#VALUE!"
    assert calculate("=SORT({3;1;2},1,E1)", {"E1": ""}) == "#VALUE!"
    assert calculate("=SORT({3;1;2},E1,-1)", {"E1": " "}) == "#VALUE!"
    # An error argument propagates instead of defaulting or masking it, even
    # beside an omitted argument or an otherwise invalid one.
    assert calculate("=SORT({3;1;2},1/0,-1)") == "#DIV/0!"
    assert calculate("=SORT({3;1;2},1,NA())") == "#N/A"
    assert calculate("=SORT({3;1;2},,NA())") == "#N/A"
    assert calculate("=SORT({3;1;2},NA(),)") == "#N/A"
    assert calculate("=SORT({3;1;2},0,NA())") == "#N/A"
    assert calculate("=SORT({3;1;2},1,1,#REF!)") == "#REF!"


def test_sortby_defaults_an_omitted_order_to_ascending() -> None:
    # Like SORT, an omitted sort_order defaults to ascending, whether it is
    # the trailing argument or left empty before a later key.
    assert calculate('=TEXTJOIN(",",TRUE,SORTBY({3;1;2},{3;1;2},))') == "1,2,3"
    assert calculate('=TEXTJOIN(",",TRUE,SORTBY({"a";"b";"c"},{2;1;2},,{3;2;1},-1))') == "b,a,c"
    # An explicit 0, empty or blank text, and a blank cell still give #VALUE!,
    # and an error order propagates.
    for given in ("0", '""', '" "', "E1"):
        assert calculate(f"=SORTBY({{3;1;2}},{{3;1;2}},{given})") == "#VALUE!"
    assert calculate("=SORTBY({3;1;2},{3;1;2},NA())") == "#N/A"


def test_drop_and_take_read_counts_like_excel() -> None:
    grid = "{1,2,3;4,5,6;7,8,9}"
    assert calculate(f"=DROP({grid},-5)") == "#CALC!"
    assert calculate(f"=DROP({grid},1,-5)") == "#CALC!"
    assert calculate(f"=SUM(DROP({grid},-2))") == 6
    assert calculate(f'=TAKE({grid},0,"x")') == "#VALUE!"
    assert calculate(f'=DROP({grid},3,"x")') == "#VALUE!"


def test_roman_boolean_forms() -> None:
    assert calculate("=ROMAN(499,TRUE)") == "CDXCIX"
    assert calculate("=ROMAN(499,A1)", {"A1": True}) == "CDXCIX"
    assert calculate("=ROMAN(499,FALSE)") == "ID"
    assert calculate("=ROMAN(499,A1)", {"A1": False}) == "ID"
    assert calculate("=ROMAN(499,)") == "CDXCIX"
    assert calculate("=ROMAN(499,1)") == "LDVLIV"
    assert calculate('=ROMAN(499,"TRUE")') == "#VALUE!"


def test_new_functions() -> None:
    assert calculate("=BASE(255,16)") == "FF" and calculate('=DECIMAL("ff",16)') == 255
    assert calculate("=ROMAN(499,4)") == "ID" and calculate('=ARABIC("MCMXCIV")') == 1994
    assert calculate("=DEC2BIN(-1)") == "1111111111" and calculate('=HEX2DEC("FFFFFFFFFF")') == -1
    assert calculate("=BITXOR(5,3)") == 6 and calculate("=BITLSHIFT(1,4)") == 16
    assert calculate("=FACTDOUBLE(7)") == 105 and calculate("=MULTINOMIAL(2,3,4)") == 1260
    assert calculate("=ACOSH(1)") == 0 and calculate("=COT(1)") > 0.64
    assert calculate('=TEXTBEFORE("a,b,c",",",-1)') == "a,b"
    assert calculate('=TEXTAFTER("a,b,c",",",2)') == "c"
    assert calculate('=INDEX(TEXTSPLIT("a,b;c,d",",",";"),2,2)') == "d"
    assert calculate("=INDEX(TOCOL({1,2;3,4}),3)") == 3
    assert calculate("=MDETERM({1,2;3,4})") == -2
    assert calculate("=SUM(TRANSPOSE({1,2,3}))") == 6
    assert calculate("=ADDRESS(5,28,2)") == "AB$5"
    assert calculate("=NORMDIST(0,0,1,TRUE)") == 0.5


def test_bit_shifts_overflow_as_in_excel() -> None:
    assert calculate("=BITLSHIFT(1,47)") == 2**47
    for overflowing in ("1,48", "3,47", "32,48", f"{2**47 + 1},1", f"{2**47 + 1},6"):
        assert calculate(f"=BITLSHIFT({overflowing})") == "#NUM!"
    assert calculate("=BITRSHIFT(1,-48)") == "#NUM!"
    # Excel gives 0, not #NUM!, once it shifts by more than 48 bits.
    for emptied in ("1,49", "3,52", "1,53", f"{2**47 + 1},53", "0,48"):
        assert calculate(f"=BITLSHIFT({emptied})") == 0
    assert calculate("=BITRSHIFT(1,-49)") == 0
    assert calculate("=BITRSHIFT(1,53)") == 0
    assert calculate("=BITLSHIFT(1,54)") == calculate("=BITRSHIFT(1,54)") == "#NUM!"
    assert calculate("=BITLSHIFT(0,54)") == calculate("=BITRSHIFT(0,-1000)") == 0


def test_empty_criteria_count_formulas_returning_empty_text() -> None:
    cells = {"A1": 1, "A2": 2, "A3": '=""', "A5": "x", "B3": 30, "B4": 40}
    # "" counts the blank A4 and the formula returning "" in A3, as COUNTBLANK
    # does; "=" counts only the blank, and "<>" counts A3 as not blank.
    assert calculate('=COUNTIF(A1:A5,"")', cells) == 2
    assert calculate('=COUNTIF(A1:A5,"=")', cells) == 1
    assert calculate('=COUNTIF(A1:A5,"<>")', cells) == 4
    assert calculate('=COUNTIFS(A1:A5,"")', cells) == 2
    assert calculate('=SUMIF(A1:A5,"",B1:B5)', cells) == 70
    assert calculate('=SUMIF(A1:A5,"=",B1:B5)', cells) == 40


def test_a_bare_ordering_operator_matches_nothing() -> None:
    cells = {"A1": 1, "A2": 0, "A3": '=""', "A5": "x", "B1": 1, "B2": 2, "B3": 4, "B5": 16}
    for operator in ("<", ">", "<=", ">="):
        assert calculate(f'=COUNTIF(A1:A5,"{operator}")', cells) == 0
        assert calculate(f'=SUMIFS(B1:B5,A1:A5,"{operator}")', cells) == 0
    database = {f"A{r + 1}": v for r, v in enumerate(["V", 1, 0, '=""', None, "x"])}
    database |= {f"B{r + 1}": v for r, v in enumerate(["W", 1, 2, 4, 8, 16])}
    database |= {"D1": "V", "D2": ">", "E1": "V", "E2": ">="}
    assert calculate("=DCOUNTA(A1:B6,2,D1:D2)", database) == 0
    assert calculate("=DSUM(A1:B6,2,E1:E2)", database) == 0


def test_conditional_aggregates_match_error_criteria_and_propagate_range_errors() -> None:
    cells = {"A1": "=NA()", "A2": "=1/0", "A3": "=NA()", "B1": 10, "B2": 20, "B3": 30}
    assert calculate("=COUNTIF(A1:A3,#N/A)", cells) == 2
    assert calculate("=COUNTIF(A1:A3,NA())", cells) == 2
    assert calculate("=COUNTIF(A1:A3,1/0)", cells) == 1
    assert calculate('=COUNTIFS(A1:A3,#N/A,B1:B3,">15")', cells) == 1
    assert calculate("=SUMIFS(B1:B3,A1:A3,#N/A)", cells) == 40
    assert calculate("=AVERAGEIFS(B1:B3,A1:A3,#N/A)", cells) == 20
    assert calculate("=MINIFS(B1:B3,A1:A3,#N/A)", cells) == 10
    assert calculate("=MAXIFS(B1:B3,A1:A3,#N/A)", cells) == 30
    # Range arguments that evaluate to errors still propagate their error code.
    assert calculate("=COUNTIF(#REF!,1)", cells) == "#REF!"
    assert calculate("=COUNTIF(#REF!,#N/A)", cells) == "#REF!"
    assert calculate("=COUNTIFS(A1:A3,#N/A,#REF!,1)", cells) == "#REF!"
    assert calculate("=SUMIFS(#REF!,A1:A3,#N/A)", cells) == "#REF!"
    assert calculate("=SUMIFS(B1:B3,#REF!,#N/A)", cells) == "#REF!"
    assert calculate("=SUMIFS(B1:B2,A1:A3,1,#REF!,1)", cells) == "#REF!"
    assert calculate("=SUMIFS(B1:B2,A1:A3,1)", cells) == "#VALUE!"
    assert calculate("=SUMIF(#REF!,1,B1:B3)", cells) == "#REF!"
    assert calculate("=SUMIF(A1:A3,1,#REF!)", cells) == "#REF!"
    assert calculate("=AVERAGEIF(#REF!,1,B1:B3)", cells) == "#REF!"


def test_dcount_passes_over_errors_the_other_database_functions_return() -> None:
    cells = {"A1": "V", "A2": 1, "A3": "=NA()", "A4": 3, "C1": "V"}
    assert calculate('=DCOUNT(A1:A4,"V",C1:C2)', cells) == 2
    assert calculate('=DCOUNTA(A1:A4,"V",C1:C2)', cells) == 3
    assert calculate('=DSUM(A1:A4,"V",C1:C2)', cells) == "#N/A"


def test_textjoin_takes_several_delimiters_in_turn() -> None:
    # The third example of Microsoft's TEXTJOIN page.
    rows = [
        ("Tulsa", "OK", "74133", "US"),
        ("Seattle", "WA", "98109", "US"),
        ("Iselin", "NJ", "08830", "US"),
        ("Fort Lauderdale", "FL", "33309", "US"),
        ("Tempe", "AZ", "85285", "US"),
        ("end",),
        (",", ",", ",", ";"),
    ]
    cells = {f"{'ABCD'[c]}{r}": v for r, row in enumerate(rows, 2) for c, v in enumerate(row)}
    assert calculate("=TEXTJOIN(A8:D8, TRUE, A2:D7)", cells) == (
        "Tulsa,OK,74133,US;Seattle,WA,98109,US;Iselin,NJ,08830,US;"
        "Fort Lauderdale,FL,33309,US;Tempe,AZ,85285,US;end"
    )
    assert calculate('=TEXTJOIN({"-","/"},FALSE,1,2,3,4)') == "1-2/3-4"
    assert calculate('=TEXTJOIN({"-","/"},FALSE,"a")') == "a"
    assert calculate("=TEXTJOIN(A1:B1,FALSE,1,2,3)", {"A1": "-", "B1": "=NA()"}) == "#N/A"
    assert calculate('=TEXTJOIN({"-","/"},FALSE,REPT("a",20000),REPT("b",12767))') == "#VALUE!"


def test_financial_functions_return_errors_instead_of_complex_or_zero_division() -> None:
    for formula in (
        "=PV(-2,0.5,100)",
        "=FV(-2,0.5,100)",
        "=PMT(-2,0.5,100)",
        "=IPMT(-2,1.5,3,100)",
        "=PPMT(-2,1.5,3,100)",
        "=MIRR({-100,-50,100},-1.2,0.1)",
        "=PV(-1,0,100)",
        "=PMT(-1,1,100,0,1)",
        "=PMT(-2,2,100)",
        "=PMT(-3,3,100)",
        "=PMT(-0.9999,100,100,50)",
        "=IPMT(-2,1.5,2,100)",
        "=IPMT(-1,1,2,100)",
        "=IPMT(0.1,3,2,100)",
    ):
        assert calculate(formula) == "#NUM!"

    for formula in (
        "=PV(-1,2,100,100)",
        "=FV(-1,-1,100)",
        "=NPER(0,0,100,50)",
        "=NPER(1E-17,1,-50,-100)",
        "=MIRR({100,-100},-1,0.1)",
        "=MIRR({-100,-100,50},-2,0.1)",
        "=MIRR({-100,-50,100},0.1,-1)",
        "=MIRR({5,5},0,0)",
    ):
        assert calculate(formula) == "#DIV/0!"


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=IPMT(-1,1,3,100,50,1)", 0),
        ("=IPMT(0.1,2.5,2,100)", -2.6814412863253954),
        ("=PPMT(0.1,1,0.5,100)", -204.88088481701516),
        ("=PMT(1E-17,4,100,50,1)", -37.5),
        ("=PMT(2E-16,2,100,50)", -75),
        ("=PMT(2E-16,0.5,100,50)", -300),
        ("=PMT(2,1000,300)", -600),
        ("=MIRR({-100,200},-1,0.1)", 1),
        ("=MIRR({100,-100},-2,0)", -2),
        ("=MIRR({-100,-30,50,-100},-2,0.1)", -2.2239034103416606),
        ("=MIRR({0,-30,0},0,0)", -1),
    ],
)
def test_financial_functions_at_unusual_rates_and_terms(formula: str, expected: float) -> None:
    assert calculate(formula) == pytest.approx(expected, rel=1e-9)


def test_intl_workday_functions_read_weekend_mask_strings_from_cells() -> None:
    assert calculate("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,10),A1)", {"A1": "0000011"}) == 8
    assert calculate("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,10),A1)", {"A1": "0000001"}) == 9
    assert calculate("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,10),A1)", {"A1": "1000000"}) == 9
    assert calculate("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,10),A1)", {"A1": "1111111"}) == 0
    assert calculate("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,10),A1)", {"A1": 11}) == 9
    assert (
        calculate("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,10),A1)", {"A1": "00001"})
        == "#VALUE!"
    )
    assert calculate("=WORKDAY.INTL(DATE(2025,1,1),5,A1)", {"A1": "0000011"}) == calculate(
        '=WORKDAY.INTL(DATE(2025,1,1),5,"0000011")'
    )
    assert calculate("=WORKDAY.INTL(DATE(2025,1,1),5,A1)", {"A1": "1111111"}) == "#VALUE!"


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=NETWORKDAYS.INTL(45658,45667,#N/A)", "#VALUE!"),
        ("=NETWORKDAYS.INTL(45658,45667,1/0)", "#VALUE!"),
        ("=NETWORKDAYS.INTL(45658,45667,A1)", "#NUM!"),
        ("=NETWORKDAYS.INTL(#REF!,45667,#N/A)", "#VALUE!"),
        ("=NETWORKDAYS.INTL(45658,#REF!,#N/A)", "#VALUE!"),
        ("=NETWORKDAYS.INTL(45658,45667,#N/A,#REF!)", "#VALUE!"),
        ("=NETWORKDAYS.INTL(45658,45667,9999,#REF!)", "#NUM!"),
        ("=NETWORKDAYS.INTL(#REF!,45667,9999)", "#NUM!"),
        ("=NETWORKDAYS.INTL(45658,45667,1,#REF!)", "#REF!"),
        ('=NETWORKDAYS.INTL("x",45667,"bad")', "#VALUE!"),
        ('=NETWORKDAYS.INTL("x",45667,9999)', "#NUM!"),
        ('=NETWORKDAYS.INTL(45658,45667,"1111111",#REF!)', "#REF!"),
        ("=WORKDAY.INTL(45658,5,#N/A)", "#NUM!"),
        ('=WORKDAY.INTL(45658,5,9999,"45659")', "#NUM!"),
        ('=WORKDAY.INTL(45658,5,1,"45659")', 45666),
        ('=WORKDAY(45658,5,"2025-01-02")', 45666),
        ("=WORKDAY(45658,0,NA())", 45658),
        ("=WORKDAY(-1,0)", "#NUM!"),
        ("=WORKDAY(2958466,-1)", "#NUM!"),
        ("=WORKDAY(45658,-0.5)", 45657),  # rounded down
        ("=WORKDAY(45658,-0.5,NA())", "#N/A"),
        ("=WORKDAY.INTL(45658,-1.5,11)", 45656),
        ("=WORKDAY.INTL(45658,0,9999,-1)", 45658),
        ('=NETWORKDAYS.INTL(45658,45667,11,"45661")', 9),
        ("=NETWORKDAYS.INTL(45658,45667,11,{45661})", 8),
        ('=NETWORKDAYS.INTL(45658,45667,"0000110",45660)', 6),
        ('=NETWORKDAYS.INTL(45667,45658,"0000110",45660)', -6),
        ('=NETWORKDAYS.INTL(45658,45667,"0000110",{45660})', 7),
        ('=NETWORKDAYS(45658,45667,{"45659","45660"})', 6),
        ('=NETWORKDAYS(45658,45667,"abc")', "#VALUE!"),
        ("=NETWORKDAYS(45658,45667,TRUE)", "#VALUE!"),
        ("=NETWORKDAYS(45658,45667,-1)", "#NUM!"),
        ("=NETWORKDAYS(45658,45667,3000000)", "#NUM!"),
        ("=WORKDAY.INTL(45658,5,1/0)", "#NUM!"),
        ("=WORKDAY.INTL(45658,5,A1)", "#NUM!"),
        ("=WORKDAY.INTL(#REF!,5,#N/A)", "#REF!"),
        ("=WORKDAY.INTL(45658,#REF!,#N/A)", "#REF!"),
        ("=WORKDAY.INTL(45658,5,#N/A,#REF!)", "#REF!"),
        ("=WORKDAY.INTL(45658,5,9999,#REF!)", "#REF!"),
        ("=WORKDAY.INTL(#REF!,5,9999)", "#REF!"),
        ("=WORKDAY.INTL(45658,5,1,#REF!)", "#REF!"),
        ('=WORKDAY.INTL("x",5,"bad")', "#VALUE!"),
        ('=WORKDAY.INTL("x",5,9999)', "#VALUE!"),
        ('=WORKDAY.INTL(45658,5,"1111111",#REF!)', "#REF!"),
    ],
)
def test_errors_in_intl_workday_arguments(formula: str, expected: str) -> None:
    assert calculate(formula) == expected


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=CUMPRINC(0.1,360,100,1,360,0)", -100.0),
        ("=CUMPRINC(0.2,360,100,1,360,0)", -100.00000000000001),
        ("=PMT(-0.9991,100,100,10000)", -9991.0),
        ("=PMT(1E-17,4,1E15,-1E15)", -0.01),
        ("=PMT(1E-200,1E-200,100)", "#NUM!"),
        ("=FV(-9,1/3,100)", -33.33333333333333),
        ("=PV(-9,1/3,100)", 16.666666666666668),
        ("=FV(-2,4294967295,100)", "#NUM!"),
        ("=PPMT(1000,119,120,1000)", -0.9980029960049944),
        ("=PPMT(5000,5,5,1000)", -999.8000399920011),
        ("=IPMT(5,19,20,1000,500,1)", -798.6111111111113),
        ("=IPMT(5,19,20,1000,-1000,0)", -5000.0),
        ("=RATE(1200,-10,1000)", 0.009999934779351275),
        ("=RATE(3,-10,100,0,0,-0.9)", -0.4244174438316307),
        ("=RATE(7,-10,100,0,0,-0.9)", -0.08196774049876546),
        ("=RATE(12,-100,0,1000,0,-0.9)", "#NUM!"),
        ("=RATE(5,-300,1000,0,0,-0.9)", 0.1523823711669601),
        ("=RATE(-5,-300,1000)", "#NUM!"),
        ("=RATE(0,-1,1000,-1000)", "#NUM!"),
        ("=RATE(60,-12.73,1000,0,1,-0.9)", "#NUM!"),
        ("=BINOM.INV(3,0.5,BINOM.DIST(0,3,0.5,TRUE))", 1.0),
        ("=BINOM.INV(3,0.5,0.125)", 0.0),
        ("=BINOM.INV(1,0.5,0.5)", 1.0),
        ("=BINOM.INV(1,0.001,0.999)", 1.0),
        ("=RATE(6000,-10,1000,0,0,0.01)", 0.01),
        ("=RATE(1580,-12,1000)", 0.011999999921662168),
        ("=RATE(1600,-12,1000)", "#NUM!"),
        ("=RATE(2,0,100000000,-0.00001)", -0.9999996836545062),
        ("=RATE(10000,-200,100000,0,0,0.01)", 0.0019999999957945286),
        ("=ODDLPRICE(44801,44803,43890,0.05,0.06,105,4,3)", 105.02717391304348),
        ("=PERCENTRANK({5},5)", 1.0),
        ("=PERCENTRANK({1,2},5,0)", "#N/A"),
        ("=PERCENTRANK({1,2},1,0)", "#NUM!"),
        ("=PERCENTRANK.EXC({5},5)", 1.0),
        ("=Z.TEST({5,5},1)", "#DIV/0!"),
        (
            "=ODDLPRICE(DATE(2022,8,28)+10,DATE(2022,8,28)+200,DATE(2022,8,28),0.05,0.06,100,4,0)",
            99.5230304273478,
        ),
        (
            "=ODDLPRICE(DATE(2021,2,28)+150,DATE(2021,2,28)+400,DATE(2021,2,28),0.05,0.06,100,2,0)",
            99.29751633372702,
        ),
        ("=ODDLPRICE(DATE(2022,8,29),DATE(2022,8,30),DATE(2020,2,29),0.05,0.06,100,4,3)", 100.0),
        (
            "=ODDLYIELD(DATE(2019,8,30),DATE(2021,2,28),DATE(2018,2,28),0.05,99.5,105,2,0)",
            0.08140250605674743,
        ),
        (
            "=ODDLYIELD(DATE(2020,7,28),DATE(2021,11,13),DATE(2019,2,28),0.05,103,100,4,1)",
            0.024352301833122997,
        ),
        (
            "=ODDLYIELD(DATE(2020,11,10),DATE(2020,12,1),DATE(2018,3,31),0.05,95,105,4,4)",
            1.6327579875137723,
        ),
        (
            "=ODDLYIELD(DATE(2023,9,18),DATE(2023,11,21),DATE(2021,12,9),0.05,103,100,1,1)",
            -0.10823856679319192,
        ),
        (
            "=ODDLYIELD(DATE(2021,11,18),DATE(2023,11,25),DATE(2021,5,3),0,95,105,2,4)",
            0.052124809961630346,
        ),
        (
            "=ODDLPRICE(DATE(2020,2,29),DATE(2021,8,30),DATE(2019,8,30),0,0.06,100,4,0)",
            91.77087535296491,
        ),
        (
            "=ODDLPRICE(DATE(2020,2,29),DATE(2021,8,30),DATE(2019,8,30),0,0.06,100,2,4)",
            91.74311926605503,
        ),
        (
            "=ODDLPRICE(DATE(2021,2,28),DATE(2022,8,29),DATE(2020,4,17),0.05,0.06,100,4,1)",
            98.26586292518026,
        ),
        (
            "=ODDLPRICE(DATE(2021,2,28),DATE(2023,1,31),DATE(2020,2,29),0,0.06,100,1,1)",
            89.65415602279427,
        ),
        (
            "=ODDLPRICE(DATE(2021,2,28),DATE(2021,9,30),DATE(2018,7,21),0,0.06,100,1,2)",
            96.60173618462841,
        ),
    ],
)
def test_loans_searches_ties_and_odd_last_periods(formula: str, expected: object) -> None:
    result = calculate(formula)
    assert result == (expected if isinstance(expected, str) else pytest.approx(expected, rel=1e-9))


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ('=NUMBERVALUE("$1,234")', 1234),
        ('=NUMBERVALUE("$ 1,234.50")', 1234.5),
        ('=NUMBERVALUE("-$5")', -5),
        ('=NUMBERVALUE("$-5")', -5),
        ('=NUMBERVALUE("(123)")', -123),
        ('=NUMBERVALUE("($123.45)")', -123.45),
        ('=NUMBERVALUE("(1.234,5)",",",".")', -1234.5),
        ('=NUMBERVALUE("$1.234,5",",",".")', 1234.5),
        ('=NUMBERVALUE("(-5)")', "#VALUE!"),
        ('=NUMBERVALUE("5$")', "#VALUE!"),
        # Percent signs: trailing ones divide what is left, a leading one is read as VALUE reads it.
        ('=NUMBERVALUE("$12%")', 0.12),
        ('=NUMBERVALUE("(12%)")', -0.12),
        ('=NUMBERVALUE("(5)%")', -0.05),
        ('=NUMBERVALUE("%5")', 0.05),
        ('=NUMBERVALUE("%5%")', 0.0005),
        ('=NUMBERVALUE("%%5")', "#VALUE!"),
        ('=NUMBERVALUE("5%1")', "#VALUE!"),
        # Times, with the decimal separator of the arguments in the seconds.
        ('=NUMBERVALUE("1:30")', 0.0625),
        ('=NUMBERVALUE("25:00")', 25 / 24),
        ('=NUMBERVALUE("1:30:15")', 5415 / 86400),
        ('=NUMBERVALUE("10:30,5",",",".")', 630.5 / 86400),
        ('=NUMBERVALUE("1,5:30",",",".")', "#VALUE!"),
        ('=NUMBERVALUE("1:30",":")', 1.3),
        ('=NUMBERVALUE("1:30 PM")', "#VALUE!"),
        ('=NUMBERVALUE("2020-01-15")', 43845),
        # Only the first character of a longer separator counts; an empty one is an error.
        ('=NUMBERVALUE("1a5","ab")', 1.5),
        ('=NUMBERVALUE("1b5","ab")', "#VALUE!"),
        ('=NUMBERVALUE("1c5","ab","cd")', 15),
        ('=NUMBERVALUE("5","")', "#VALUE!"),
        ('=NUMBERVALUE("1,5",",","")', "#VALUE!"),
        # A group separator after the decimal separator, or one of Excel's own left in place.
        ('=NUMBERVALUE(".5,")', "#VALUE!"),
        ('=NUMBERVALUE("1,234","."," ")', 1234),
        ('=NUMBERVALUE("1.234,5",",","x")', "#VALUE!"),
        # Spaces, tabs and line breaks are dropped, other white space is not.
        ('=NUMBERVALUE("1"&CHAR(9)&"2"&CHAR(10)&"3"&CHAR(13)&"4")', 1234),
        ('=NUMBERVALUE("1"&CHAR(160)&"2")', "#VALUE!"),
        ('=NUMBERVALUE("1"&CHAR(11)&"2")', "#VALUE!"),
        ('=NUMBERVALUE("1"&UNICHAR(12288)&"2")', "#VALUE!"),
    ],
)
def test_numbervalue_reads_text_as_value_does_once_the_separators_are_excels(
    formula: str, expected: object
) -> None:
    result = calculate(formula)
    assert result == (expected if isinstance(expected, str) else pytest.approx(expected, rel=1e-12))


@pytest.mark.parametrize("text", ["1/2/2020", "15-Jan-2020", "Jan 15", "1 1/2"])
def test_numbervalue_leaves_text_that_may_be_a_date_uncalculated(text: str) -> None:
    with pytest.raises(UncalculableError, match="date"):
        calculate(f'=NUMBERVALUE("{text}")')
