"""The calculator's distributions, regression, database, engineering and security functions.

Excel's own results for each of these are pinned by formula_golden.json; these tests state the
values a reader can check by hand, and the places where the calculator declines to answer.
"""

import json
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_mcp.calc.engine import Engine
from excel_mcp.calc.registry import FUNCTIONS
from excel_mcp.calc.values import ExcelError, UncalculableError
from excel_mcp.xlfn import add_prefixes
from tests.test_calc_parity import calculate


def test_argument_counts_cover_what_excel_accepts() -> None:
    known = json.loads(
        (Path(__file__).parent.parent / "src" / "excel_mcp" / "function_arguments.json").read_text()
    )
    narrower = {
        name: (function.min_args, function.max_args, known[name])
        for name, function in FUNCTIONS.items()
        if name in known
        and (function.min_args > known[name][0] or function.max_args < min(known[name][1], 254))
    }
    # INDEX's fourth argument selects an area of a union; Excel parses BYROW(x) and BYCOL(x).
    assert set(narrower) <= {"INDEX", "BYROW", "BYCOL"}
    wider = {
        name: (function.max_args, known[name][1])
        for name, function in FUNCTIONS.items()
        if name in known
        and known[name][1] < 253  # 253 (MAXIFS, in pairs) and up mean "any number"
        and function.max_args > known[name][1]
    }
    assert wider == {}


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=CHISQ.INV.RT(0.05,10)", 18.307038053275146),
        ("=CHISQ.DIST(3.5,4,TRUE)", 0.522121655511276),
        ("=T.INV.2T(0.05,10)", 2.2281388519649385),
        ("=T.DIST.RT(2,10)", 0.036694018),
        ("=F.INV.RT(0.05,3,5)", 5.409451318117446),
        ("=GAMMA.INV(0.5,3,2)", 5.348120627447115),
        ("=BETA.DIST(0.5,2,3,TRUE)", 0.6875),
        ("=BETA.INV(0.6875,2,3)", 0.5),
        ("=WEIBULL.DIST(2,2,3,TRUE)", 0.3588196115700454),
        ("=HYPGEOM.DIST(1,4,8,20,FALSE)", 0.3632610939112487),
        ("=NEGBINOM.DIST(3,2,0.5,FALSE)", 0.125),
        ("=BINOM.INV(10,0.5,0.5)", 5),
        ("=BINOM.DIST.RANGE(10,0.5,3,5)", 0.568359375),
        ("=CONFIDENCE.T(0.05,2,10)", 1.430713811941329),
        ("=Z.TEST({1,2,3,4,5},3)", 0.5),
    ],
)
def test_distributions(formula: str, expected: float) -> None:
    assert calculate(formula) == pytest.approx(expected, rel=1e-6)


def test_excels_distribution_limits() -> None:
    assert calculate("=CHISQ.DIST(3,10000000001,TRUE)") == "#NUM!"
    assert calculate("=T.DIST(1,0,FALSE)") == "#DIV/0!"
    assert calculate("=BETA.DIST(0,1,1,FALSE)") == "#NUM!"
    assert calculate("=BETA.INV(1,2,3)") == "#NUM!"
    assert calculate("=NEGBINOM.DIST(1,1,1,TRUE)") == "#NUM!"
    assert calculate("=PROB({1,2},{0.5,0.5},1)") == 0.5
    assert calculate("=PROB({1,2},{0.5,0.4},1)") == "#NUM!"


def test_an_f_distribution_with_huge_degrees_of_freedom_keeps_its_digits() -> None:
    assert calculate("=F.DIST.RT(2.5,5,10000000000)") == pytest.approx(
        0.028543123393529754, rel=1e-9
    )
    assert calculate("=T.DIST.RT(1.5,10000000000)") == pytest.approx(0.06680720128464304, rel=1e-9)


def test_chi_square_test_skips_pairs_with_a_blank() -> None:
    cells = {"A1": 10, "B1": 20, "C1": 30, "A2": 12, "B2": 18, "C2": 28}
    assert calculate("=CHISQ.TEST(A1:C1,A2:C2)", cells) == pytest.approx(
        calculate("=CHISQ.DIST.RT(4/12+4/18+4/28,2)"), rel=1e-12
    )


def test_linest_returns_the_coefficients_in_reverse_with_statistics() -> None:
    cells = {f"A{i}": 2 * i + 1 + (i % 2) / 10 for i in range(1, 6)}
    cells |= {f"B{i}": i for i in range(1, 6)}
    assert calculate("=INDEX(LINEST(A1:A5,B1:B5),1,1)", cells) == pytest.approx(2, abs=0.1)
    assert calculate("=INDEX(LINEST(A1:A5,B1:B5,TRUE,TRUE),4,2)", cells) == 3
    assert calculate("=INDEX(LINEST(A1:A5,B1:B5,FALSE,TRUE),1,2)", cells) == 0
    assert 0.99 < calculate("=INDEX(LINEST(A1:A5,B1:B5,TRUE,TRUE),3,1)", cells) <= 1


def test_the_statistics_of_a_perfect_fit_are_left_uncalculated() -> None:
    cells = {f"A{i}": 2 * i + 1 for i in range(1, 6)} | {f"B{i}": i for i in range(1, 6)}
    assert calculate("=INDEX(LINEST(A1:A5,B1:B5),1,1)", cells) == pytest.approx(2)
    assert calculate("=INDEX(LINEST(A1:A5,B1:B5),1,2)", cells) == pytest.approx(1)
    with pytest.raises(UncalculableError):
        calculate("=INDEX(LINEST(A1:A5,B1:B5,TRUE,TRUE),4,1)", cells)


def test_linest_drops_a_repeated_column_and_keeps_the_larger_one() -> None:
    cells = {f"A{i}": y for i, y in enumerate([1.5, 3.1, 4.4, 6.2, 7.1], 1)}
    cells |= {f"B{i}": i for i in range(1, 6)} | {f"C{i}": 2 * i for i in range(1, 6)}
    assert calculate("=INDEX(LINEST(A1:A5,B1:C5),1,1)", cells) != 0
    assert calculate("=INDEX(LINEST(A1:A5,B1:C5),1,2)", cells) == 0
    assert calculate("=INDEX(LINEST(A1:A5,B1:C5,TRUE,TRUE),4,2)", cells) == 3


def test_regression_shapes_and_errors() -> None:
    cells = {f"A{i}": i * i for i in range(1, 5)} | {f"B{i}": i for i in range(1, 5)}
    assert calculate("=ROWS(LINEST(A1:A4,B1:B4,TRUE,TRUE))", cells) == 5
    assert calculate("=COLUMNS(LINEST(A1:A4,B1:B4,TRUE,TRUE))", cells) == 2
    assert calculate("=INDEX(LINEST(A1:A4,B1:B3),1,1)", cells) == "#REF!"
    assert calculate("=INDEX(LOGEST({1,2,0,4},{1,2,3,4}),1,1)") == "#NUM!"
    assert calculate("=INDEX(GROWTH(A1:A4,B1:B4,{5}),1,1)", cells) == pytest.approx(
        calculate("=EXP(INDEX(TREND(LN(A1:A4),B1:B4,{5}),1,1))", cells)
    )


def test_statistics_on_text_and_logical_values() -> None:
    cells = {"A1": 1, "A2": "x", "A3": True, "A4": 4}
    assert calculate("=AVERAGEA(A1:A4)", cells) == 1.5
    assert calculate("=VARA(A1:A4)", cells) == pytest.approx(3.0)
    assert calculate("=STDEVPA(A1:A4)", cells) == pytest.approx(1.5)
    assert calculate("=AVERAGEA({1,TRUE,4})") == 2.5
    assert calculate("=SKEW.P(1,2,9)") == pytest.approx(0.6654688661238354)
    assert calculate("=TRIMMEAN({1,2,3,4,5,6,7,8,9,10},0.2)") == 5.5
    assert calculate("=INDEX(FREQUENCY({1,2,3,4},{2,1}),1)") == 1
    assert calculate("=ROWS(MODE.MULT({1,1,2,2}))") == 2


def test_database_functions_use_and_across_a_row_and_or_across_rows() -> None:
    cells = {
        "A1": "Tree", "B1": "Height", "C1": "Yield",
        "A2": "Apple", "B2": 18, "C2": 14,
        "A3": "Pear", "B3": 12, "C3": 10,
        "A4": "Apple", "B4": 9, "C4": 6,
        "E1": "Tree", "F1": "Height",
        "E2": "Apple", "F2": ">10",
        "E3": "Pear",
        "H1": "Tree", "H2": "App",
    }  # fmt: skip
    assert calculate('=DSUM(A1:C4,"Yield",E1:F2)', cells) == 14
    assert calculate('=DSUM(A1:C4,"Yield",E1:F3)', cells) == 24
    assert calculate("=DCOUNT(A1:C4,3,E1:F3)", cells) == 2
    assert calculate("=DCOUNTA(A1:C4,,E1:F3)", cells) == 2
    assert calculate('=DSUM(A1:C4,"Yield",H1:H2)', cells) == 20  # plain text matches a start
    assert calculate('=DGET(A1:C4,"Yield",E1:F2)', cells) == 14
    assert calculate('=DGET(A1:C4,"Yield",H1:H2)', cells) == "#NUM!"
    assert calculate('=DMAX(A1:C4,"Yield",E1:E3)', cells) == 14
    assert calculate('=DSUM(A1:C4,"Nothing",E1:F2)', cells) == "#VALUE!"


def test_computed_criteria_move_down_with_each_record() -> None:
    cells = {
        "A1": "N", "B1": "M", "A2": 1, "B2": 5, "A3": 2, "B3": 5, "A4": 3, "B4": 5,
        "D1": "Calc", "D2": "=A2>1",
    }  # fmt: skip
    assert calculate('=DSUM(A1:B4,"N",D1:D2)', cells) == 5


def test_complex_numbers_round_trip_as_text() -> None:
    assert calculate("=COMPLEX(3,4)") == "3+4i"
    assert calculate('=IMABS("3+4i")') == 5
    assert calculate('=IMPRODUCT("1+i","1-i")') == "2"
    assert calculate('=IMDIV("1","i")') == "-i"
    assert calculate('=IMSQRT("4")') == "2"
    assert calculate('=IMSUM("1+i","2j")') == "#VALUE!"
    assert calculate('=IMSUB("1+i","2j")') == "#NUM!"
    assert calculate('=IMREAL("3 + 4i")') == 3
    assert calculate('=COMPLEX(0,1,"j")') == "j"
    assert calculate('=IMSEC("1+i")') != "#NAME?"


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ('=CONVERT(1,"mi","km")', 1.609344),
        ('=CONVERT(100,"C","F")', 212),
        ('=CONVERT(1,"kibyte","bit")', 8192),
        ('=CONVERT(1,"km2","m2")', 1_000_000),
        ('=CONVERT(2,"hr","mn")', 120),
        ('=CONVERT(1,"pc","c")', 1e-12),
    ],
)
def test_convert(formula: str, expected: float) -> None:
    assert calculate(formula) == pytest.approx(expected, rel=1e-12)


def test_convert_refuses_unknown_units_and_other_groups() -> None:
    assert calculate('=CONVERT(1,"m","kg")') == "#N/A"
    assert calculate('=CONVERT(1,"xx","m")') == "#N/A"
    assert calculate('=CONVERT(1,"ki","bit")') == "#N/A"
    assert calculate('=CONVERT(TRUE,"m","ft")') == "#VALUE!"


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=BESSELJ(1,0)", 0.7651976865579666),
        ("=BESSELY(1,0)", 0.08825696421567697),
        ("=BESSELI(1,1)", 0.5651591039924851),
        ("=BESSELK(1,1)", 0.6019072301972346),
    ],
)
def test_bessel_functions(formula: str, expected: float) -> None:
    assert calculate(formula) == pytest.approx(expected, rel=1e-8)


def test_bessel_limits_follow_excel() -> None:
    assert calculate("=BESSELJ(134217728,0)") == "#NUM!"
    assert calculate("=BESSELI(709.8,0)") == "#NUM!"
    assert calculate("=BESSELK(0,0)") == "#NUM!"
    assert calculate("=BESSELJ(1,TRUE)") == "#VALUE!"


def test_urls_are_encoded_as_utf8() -> None:
    assert calculate('=ENCODEURL("a b&c~")') == "a%20b%26c%7E"
    assert calculate("=ENCODEURL(UNICHAR(233))") == "%C3%A9"


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ('=TEXTAFTER("Weiß|1234","|",1,1)', "1234"),
        ('=TEXTBEFORE("Weiß|1234","|",1,1)', "Weiß"),
        ('=INDEX(TEXTSPLIT("Weiß|1234","|",,FALSE,1),1,2)', "1234"),
        ('=TEXTBEFORE("Weiß","s",1,1)', "#N/A"),
        ('=TEXTAFTER("aßb","ss",1,1)', "#N/A"),
        ('=TEXTAFTER("aSSb","ß",1,1)', "#N/A"),
        ('=TEXTAFTER("aİb","i",1,1)', "b"),
    ],
)
def test_delimiters_without_case_match_character_by_character(formula: str, expected: str) -> None:
    # The results of Excel for the web.
    assert calculate(formula) == expected


@pytest.mark.parametrize(
    ("character", "delimiter", "matches"),
    [
        (0x00C9, 0x00E9, True),  # É, é
        (0x0416, 0x0436, True),  # Cyrillic Zhe
        (0x03A3, 0x03C3, True),  # Sigma
        (0x03A3, 0x03C2, False),  # Sigma, final sigma
        (0x01C5, 0x01C6, True),  # Dž, dž in one character
        (0x24B6, 0x24D0, True),  # Circled A
        (0x017F, 0x0073, False),  # Long s
        (0x1E9E, 0x00DF, False),  # Capital sharp s
        (0x00DF, 0x1E9E, False),
        (0x2126, 0x03C9, False),  # Ohm sign, omega
        (0x212A, 0x006B, False),  # Kelvin sign, k
        (0x212B, 0x00E5, False),  # Angstrom sign, a with ring
        (0x2167, 0x2177, False),  # Roman numeral eight
    ],
)
def test_delimiters_without_case_match_the_letters_excel_matches(
    character: int, delimiter: int, matches: bool
) -> None:
    # The results of Excel for the web.
    formula = f'=TEXTAFTER("x"&UNICHAR({character})&"y",UNICHAR({delimiter}),1,1)'
    assert calculate(formula) == ("y" if matches else "#N/A")


def test_securities_with_odd_periods_and_accruals() -> None:
    assert calculate("=ACCRINTM(DATE(2024,1,1),DATE(2024,7,1),0.06,1000,0)") == pytest.approx(30)
    assert calculate("=ACCRINT(DATE(2024,1,1),DATE(2024,7,1),DATE(2024,4,1),0.06,1000,2,0)") == (
        pytest.approx(15)
    )
    assert calculate(
        "=PRICEMAT(DATE(2024,6,1),DATE(2025,6,1),DATE(2024,1,1),0.05,0.06,0)"
    ) == pytest.approx(98.93867924528301)
    assert calculate("=PRICEMAT(DATE(2024,6,1),DATE(2025,6,1),DATE(2024,6,1),0.05,0.06)") == (
        "#NUM!"
    )
    assert calculate("=AMORLINC(2400,DATE(2023,12,31),DATE(2023,12,31),300,0,0.15)") == 360
    assert calculate("=AMORDEGRC(2400,DATE(2023,8,19),DATE(2023,12,31),300,1,0.6)") == "#NUM!"


def test_coupdays_on_an_actual_basis_follows_excel_at_month_ends() -> None:
    assert calculate("=COUPDAYS(DATE(2024,3,15),DATE(2024,9,30),2,1)") == 182
    assert calculate("=COUPDAYS(DATE(2024,3,15),DATE(2024,9,30),1,1)") == 366
    assert calculate("=COUPDAYS(DATE(2024,2,29),DATE(2027,8,31),4,1)") == 90
    assert calculate("=COUPDAYS(DATE(2023,12,31),DATE(2025,2,28),2,1)") == 184
    assert calculate("=COUPDAYS(DATE(2024,8,30),DATE(2027,8,31),2,1)") == 184
    assert calculate("=COUPDAYS(DATE(2024,8,31),DATE(2027,8,31),2,1)") == 181


def test_schedules_the_calculator_cannot_follow_are_left_uncalculated() -> None:
    with pytest.raises(UncalculableError):
        calculate("=ACCRINT(DATE(2024,1,15),DATE(2024,5,31),DATE(2024,6,30),0.06,1000,4)")
    with pytest.raises(UncalculableError):
        calculate("=COUPDAYS(DATE(2024,3,15),DATE(2025,1,30),4,1)")
    with pytest.raises(UncalculableError):
        calculate(
            "=ODDFPRICE(DATE(2024,1,5),DATE(2029,3,1),DATE(2022,11,11),DATE(2024,3,1),0.06,0.07,100,2,2)"
        )


def test_odd_coupon_prices_and_yields_agree() -> None:
    price = calculate(
        "=ODDFPRICE(DATE(2023,11,11),DATE(2029,3,1),DATE(2023,10,15),DATE(2024,3,1),0.0785,0.0625,100,2,1)"
    )
    back = calculate(
        f"=ODDFYIELD(DATE(2023,11,11),DATE(2029,3,1),DATE(2023,10,15),DATE(2024,3,1),0.0785,{price},100,2,1)"
    )
    assert back == pytest.approx(0.0625, rel=1e-8)
    last = calculate(
        "=ODDLPRICE(DATE(2024,2,7),DATE(2024,6,15),DATE(2023,10,15),0.0375,0.0405,100,2,0)"
    )
    assert last == pytest.approx(99.87828601472134, rel=1e-8)


def test_lambda_helpers_apply_a_lambda_to_rows_columns_and_elements() -> None:
    cells = {"A1": 1, "B1": 2, "A2": 3, "B2": 4}
    assert calculate("=INDEX(BYROW(A1:B2,LAMBDA(r,SUM(r))),2,1)", cells) == 7
    assert calculate("=INDEX(BYCOL(A1:B2,LAMBDA(c,MAX(c))),1,2)", cells) == 4
    assert calculate("=INDEX(MAP(A1:B2,LAMBDA(x,x*10)),2,2)", cells) == 40
    assert calculate("=REDUCE(0,A1:B2,LAMBDA(a,b,a+b))", cells) == 10
    assert calculate("=INDEX(SCAN(0,A1:B2,LAMBDA(a,b,a+b)),2,2)", cells) == 10
    assert calculate("=INDEX(MAKEARRAY(2,3,LAMBDA(r,c,r*c)),2,3)") == 6
    assert calculate("=INDEX(BYROW(A1:B2,SUM),1,1)", cells) == "#NAME?"
    assert calculate("=LET(f,LAMBDA(x,y,x+y),f(2,3))") == 5
    assert calculate("=LET(f,LAMBDA(x,x),f(1,2))") == "#VALUE!"
    assert calculate("=LET(f,LAMBDA(x,x),f)") == "#CALC!"
    assert calculate("=LET(f,LAMBDA(r,SUM(IF(r>1,1,0))),f(A1:B2))", cells) == 3
    assert calculate("=INDEX(MAP({1,2},{1,2,3},LAMBDA(a,b,a+b)),1,3)") == "#N/A"
    assert calculate("=INDEX(MAP({1,2,3},LAMBDA(x,{1,2})),1,1)") == "#CALC!"


def test_rate_does_not_settle_on_a_value_that_is_no_rate() -> None:
    # The search used to stop at -100%, which is no rate. A true rate of about 26% needs a guess.
    assert calculate("=RATE(12,2800,-10000)") == "#NUM!"
    assert calculate("=RATE(12,2800,-10000,0,0,25%)") == pytest.approx(0.2630061188573828)
    assert calculate("=RATE(36,-5000,100000)") == pytest.approx(0.0360068534584775)


def test_rate_finds_a_rate_at_and_near_zero() -> None:
    # Excel returns a rate near zero here, not #NUM!.
    assert calculate("=RATE(10,-100,1000)") == pytest.approx(0, abs=1e-9)
    assert calculate("=RATE(10,-100,1000,0,1)") == pytest.approx(0, abs=1e-9)
    assert calculate("=RATE(10,-90,1000,-100)") == pytest.approx(0, abs=1e-9)
    assert calculate("=RATE(10,-100.0000001,1000)") == pytest.approx(
        1.818181439904723e-10, abs=1e-12
    )
    assert calculate("=RATE(10,-99.9999999,1000)") == pytest.approx(
        -1.818181439904723e-10, abs=1e-12
    )


def test_rate_preserves_small_growth_factors_over_many_periods() -> None:
    # With no payments the growth factor is 1 / 10**9 after 3000 periods.
    assert calculate("=RATE(3000,0,1000000000,-1,0,-0.005)") == pytest.approx(
        1e-9 ** (1 / 3000) - 1, rel=1e-12
    )


def test_guesses_at_or_below_minus_one_are_errors_like_in_excel() -> None:
    assert calculate("=RATE(12,-100,1000,0,0,-1)") == "#VALUE!"
    assert calculate("=IRR({-100,1,1,1},-1)") == "#VALUE!"
    assert calculate("=XIRR({-100,110},{45000,45365},-1)") == "#NUM!"


def test_bond_yields_only_keep_the_yield_per_period_above_minus_one() -> None:
    dates = "DATE(2024,3,10),DATE(2025,1,15),DATE(2024,1,5),DATE(2024,7,15)"
    assert calculate(f"=ODDFYIELD({dates},0,250,80,4,0)") == pytest.approx(-1.1421549798244186)
    assert calculate(f"=ODDFYIELD({dates},0.05,1000,100,2,0)") == pytest.approx(-1.47678028635736)
    assert calculate("=YIELD(DATE(2024,1,1),DATE(2025,1,1),0.05,1000,100,4,0)") == pytest.approx(
        -1.7362405080372532
    )


def test_distribution_inverses_reach_the_ends_of_the_float_range() -> None:
    assert calculate("=BETA.INV(1E-300,1,1)") == pytest.approx(1e-300, rel=1e-9)
    assert calculate("=BETA.INV(1E-300,0.01,1)") == "#NUM!"
    assert calculate("=BETA.INV(0.9999999999999999,1,0.01)") == "#NUM!"
    assert calculate("=CHISQ.INV(1E-300,1)") == 0
    assert calculate("=T.INV(1E-300,1)") == pytest.approx(-3.183098861837907e299, rel=1e-9)
    assert calculate("=T.INV.2T(1E-300,1)") == pytest.approx(6.366197723675814e299, rel=1e-9)
    # About 4e599, beyond the largest float.
    assert calculate("=F.INV.RT(1E-300,1,1)") == "#NUM!"


# Results from Excel 16 on Windows.
@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=DATE(1900,2,30)", 61),
        ("=DATE(1900,1,61)", 61),
        ("=DATE(1900,1,100)", 100),
        ("=DATE(0,1,100)", 100),
        ("=DATE(1901,-10,60)", 91),
        ("=DATE(1900,1,100)=100", True),
        ("=DATE(1900,2,29)", 60),
        ("=DATE(1900,1,60)", 60),
        ("=DATE(1900,2,28)", 59),
        ("=DATE(1900,1,0)", 0),
        ("=DATE(1900,1,1)", 1),
        ("=DATE(1901,-11,1)", 1),
        ("=DATE(1900,1,-1)", "#NUM!"),
        ("=DATE(1900,0,100)", "#NUM!"),
        ("=DATE(1900,0,40)", "#NUM!"),
        ("=DATE(1901,-12,400)", "#NUM!"),
        ("=DATE(0,0,1)", "#NUM!"),
    ],
)
def test_date_counts_excels_29_february_1900(formula: str, expected: object) -> None:
    # Excel's calendar has a 29 February 1900 (serial 60), so day n counted from 1 January 1900
    # is serial n; it counts no day from a month before January 1900.
    assert calculate(formula) == expected


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=DATE(2000,1,-0.5)", 36524),
        ("=DATE(2000,1,-1.5)", 36523),
        ("=DATE(2000,1,1.9)", 36526),
        ("=DATE(2000,-0.5,1)", 36465),
        ("=DATE(1999.9,1,1)", 36161),
        ("=DATE(-0.5,1,1)", "#NUM!"),
        ("=DATE(1900,1,32767)", 32767),
        ("=DATE(1900,1,2958465)", 32767),
        ("=DATE(2000,1,32768)", 69292),
        ("=DATE(2000,1,-32768)", 3757),
        ("=DATE(2000,1,-32767.5)", 3757),
        ("=DATE(2000,1,-32769)", 69292),
        ("=DATE(2000,1,32767.9)", 69292),
        ("=DATE(9999,12,31)", 2958465),
        ("=DATE(9999,12,32)", "#NUM!"),
    ],
)
def test_date_rounds_its_arguments_down_and_caps_the_day(formula: str, expected: object) -> None:
    assert calculate(formula) == expected


def test_sequence_omitted_arguments_default_to_one() -> None:
    # Excel defaults every missing SEQUENCE argument to 1, rows included.
    assert calculate("=SUM(SEQUENCE(5,,10))") == 60
    assert calculate("=SUM(SEQUENCE(,5))") == 15
    assert calculate("=SUM(SEQUENCE(2,3,,2))") == 36
    assert calculate("=SEQUENCE(,,5)") == 5
    # At least one argument is required, so SEQUENCE() is not {1}.
    with pytest.raises(UncalculableError):
        calculate("=SEQUENCE()")


def test_sequence_omitted_is_not_explicit_zero_or_blank() -> None:
    # An explicit 0 and a blank cell are 0, where an omitted argument is 1.
    assert calculate("=SUM(SEQUENCE(2,,0))") == 1  # start 0: {0;1}
    assert calculate("=SEQUENCE(0)") == "#CALC!"
    assert calculate("=SEQUENCE(2,0)") == "#CALC!"
    assert calculate("=SEQUENCE(A1)") == "#CALC!"  # A1 blank
    assert calculate("=SEQUENCE(2,A1)") == "#CALC!"
    assert calculate("=SUM(SEQUENCE(2,2,A1))") == 6  # blank start is 0
    assert calculate("=SUM(SEQUENCE(2,2,1,A1))") == 4  # blank step is 0


def test_sequence_size_and_step_edges() -> None:
    # A negative size is #VALUE!, where zero is #CALC!; the step may be
    # zero (repeat the start) or negative (count down).
    assert calculate("=SEQUENCE(-1)") == "#VALUE!"
    assert calculate("=SEQUENCE(2,-1)") == "#VALUE!"
    assert calculate("=SUM(SEQUENCE(3,1,5,0))") == 15
    assert calculate("=SUM(SEQUENCE(3,1,5,-2))") == 9


def test_sequence_keeps_implicit_intersection_and_error_propagation() -> None:
    # A range argument is reduced to the formula cell's row (Z100 here), as
    # before, and an error in any argument is the result.
    cells = {"A100": 3, "A101": 4, "A102": 5}
    assert calculate("=SUM(SEQUENCE(A100:A102))", cells) == 6
    assert calculate("=SUM(SEQUENCE(A1:A3))", {"A1": 3, "A2": 4, "A3": 5}) == "#VALUE!"
    assert calculate("=SUM(SEQUENCE(2,1,A100:A101))", {"A100": 10, "A101": 20}) == 21
    assert calculate("=SUM(SEQUENCE(A100:A102))", {"A100": "=1/0"}) == "#DIV/0!"
    assert calculate("=SEQUENCE(1/0)") == "#DIV/0!"
    assert calculate("=SEQUENCE(2,1/0)") == "#DIV/0!"
    assert calculate("=SUM(SEQUENCE(2,1,1/0))") == "#DIV/0!"
    assert calculate("=SUM(SEQUENCE(2,1,1,1/0))") == "#DIV/0!"
    assert calculate("=SEQUENCE(0,1,1/0)") == "#DIV/0!"
    # Arguments are read in order: text that is not a number before an error is #VALUE!.
    assert calculate('=SEQUENCE("x",1/0)') == "#VALUE!"
    assert calculate('=SUM(SEQUENCE(2,2,"x",1/0))') == "#VALUE!"


def test_sequence_keeps_the_array_size_limit() -> None:
    with pytest.raises(UncalculableError):
        calculate("=SEQUENCE(100001)")
    with pytest.raises(UncalculableError):
        calculate("=SEQUENCE(100000,100000)")


def test_address_distinguishes_blank_cell_from_omitted_arguments() -> None:
    assert calculate("=ADDRESS(1,1)") == "$A$1"
    assert calculate("=ADDRESS(5,28,,FALSE)") == "R5C28"
    assert calculate("=ADDRESS(1,1,Z99)") == "#VALUE!"
    assert calculate("=ADDRESS(1,1,1,Z99)") == "R1C1"
    assert calculate("=ADDRESS(1,1,,)") == "$A$1"
    assert calculate("=ADDRESS(1,1,1,1,)") == "$A$1"
    assert calculate("=ADDRESS(1,1,1,1,Z99)") == "!$A$1"


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=SUMPRODUCT(SUMIF(A1:A4,D1:D2,B1:B4))", 218),
        ("=SUMPRODUCT(AVERAGEIF(A1:A4,D1:D2,B1:B4))", 109),
        ("=SUMPRODUCT(SUMIFS(B1:B4,A1:A4,D1:D2))", 218),
        ("=SUMPRODUCT(1/COUNTIF(A1:A4,A1:A4))", 2),
        ("=SUMPRODUCT(LARGE(B1:B4,{1,2}))", 119),
        ('=SUMPRODUCT(--ISNUMBER(MATCH(A1:A4,{"IT"},0)))', 2),
        ("=SUMPRODUCT(LARGE(B1:B4,{1,9}))", "#NUM!"),
    ],
)
def test_an_array_for_a_single_value_gives_a_result_for_each(formula: str, expected: Any) -> None:
    cells = {"A1": "IT", "A2": "HR", "A3": "IT", "A4": "HR", "D1": "IT", "D2": "HR"}
    cells |= {"B1": 61, "B2": 52, "B3": 58, "B4": 47}
    assert calculate(formula, cells) == expected


@pytest.mark.parametrize(
    "formula",
    [
        "=SUMPRODUCT(VLOOKUP({1,2},A1:B2,2,FALSE))",
        "=SUMPRODUCT(IRR({-100,60,70},{0.1,0.2}))",
        "=SUMPRODUCT(COUNTIFS(A1:A2,A1:A2,B1:B2,B1:B2))",
        "=SUMPRODUCT(COLUMNS(RANK({9;10},A1:A2,{0,1})))",
        "=SUMPRODUCT(SUMIF(A:A,A:A,B:B))",
        "=SUMPRODUCT(XLOOKUP(A1:A2,A1:A2,B1:B2))",
        "=SUMPRODUCT(MATCH(2,A1:A2,A1:A2))",
        '=SUMPRODUCT(RANK(2,A1:A2,{"1","0"}))',
        "=SUM(LARGE(B1:B2,{1,2}))",
    ],
)
def test_other_arrays_for_a_single_value_are_not_guessed(formula: str) -> None:
    with pytest.raises(UncalculableError, match="a single value is expected"):
        calculate(formula, {"A1": 1, "A2": 2, "B1": 3, "B2": 4})


def test_array_criteria_count_blanks_past_the_last_used_cell() -> None:
    cells = {"A1": 1, "B1": 2}
    assert calculate('=SUMPRODUCT(COUNTIF(A:A,{"",1}))', cells) == 1048576
    assert calculate('=SUMPRODUCT(COUNTIFS(A:A,{"",1},B:B,""))', cells) == 1048575
    assert calculate('=SUMPRODUCT(COUNTIF(1:1,{"",1}))', cells) == 16383
    assert calculate('=SUMPRODUCT(COUNTIFS(A:A,{"",1},B1:B100,""))', cells) == "#VALUE!"


def test_address_takes_arrays_and_returns_the_first_error() -> None:
    cells = {"B1": 1, "B2": 2, "B3": 3}
    assert calculate("=SUMPRODUCT(LEN(ADDRESS(B1:B3,1)))", cells) == 12
    assert calculate("=SUMPRODUCT(LEN(ADDRESS({1,2},1,{1,4})))") == len("$A$1") + len("A2")
    assert calculate("=ADDRESS(0,1,1,1,NA())") == "#N/A"


def test_subtotal_and_aggregate_do_not_skip_string_literals_mentioning_subtotal() -> None:
    cells = {
        "A1": 5,
        "A2": '=LEN("SUBTOTAL(")',
        "A3": 3,
        "A4": "=SUBTOTAL(9,A1:A1)",
        "A5": '=IF(A1=5,LEN("AGGREGATE("),0)',
    }
    # A2=9 and A5=10 are ordinary formulas (not nested calls); A4 is a real nested SUBTOTAL.
    assert calculate("=SUBTOTAL(9,A1:A5)", cells) == 27
    assert calculate("=AGGREGATE(9,0,A1:A5)", cells) == 27
    assert calculate("=SUBTOTAL(3,A1:A5)", cells) == 4


def test_subtotal_and_aggregate_count_functions_handle_error_cells() -> None:
    cells = {
        "A1": 10,
        "A2": "text",
        "A3": True,
        "A4": "=1/0",
        "A5": "=NA()",
        "A6": '=""',
        "A8": "=SUBTOTAL(9,A1:A1)",
    }
    # COUNT (2/102) counts only numbers and skips errors; COUNTA (3/103) counts errors too.
    assert calculate("=SUBTOTAL(2,A1:A8)", cells) == 1
    assert calculate("=SUBTOTAL(102,A1:A8)", cells) == 1
    assert calculate("=SUBTOTAL(3,A1:A8)", cells) == 6
    assert calculate("=SUBTOTAL(103,A1:A8)", cells) == 6
    assert calculate("=SUBTOTAL(103,A1:A8)", cells, hidden=(4,)) == 5
    assert calculate("=SUBTOTAL(3,A1:A8)", cells, hidden=(4,), filtered=True) == 5
    # Non-counting functions still propagate errors.
    assert calculate("=SUBTOTAL(9,A1:A8)", cells) == "#DIV/0!"
    # AGGREGATE options 0/1/4/5 keep errors: COUNT skips them, COUNTA counts them.
    assert calculate("=AGGREGATE(2,0,A1:A8)", cells) == 1
    assert calculate("=AGGREGATE(2,4,A1:A8)", cells) == 2
    assert calculate("=AGGREGATE(3,0,A1:A8)", cells) == 6
    assert calculate("=AGGREGATE(3,4,A1:A8)", cells) == 7
    assert calculate("=AGGREGATE(3,5,A1:A8)", cells, hidden=(4,)) == 6
    # AGGREGATE options 2/3/6/7 skip error cells before COUNTA counts them.
    assert calculate("=AGGREGATE(2,6,A1:A8)", cells) == 2
    assert calculate("=AGGREGATE(3,2,A1:A8)", cells) == 4
    assert calculate("=AGGREGATE(3,6,A1:A8)", cells) == 5
    assert calculate("=AGGREGATE(3,7,A1:A8)", cells, hidden=(2,)) == 4
    assert calculate("=AGGREGATE(9,4,A1:A8)", cells) == "#DIV/0!"


def test_subtotal_rejects_negative_and_out_of_range_function_numbers() -> None:
    cells = {"A1": 10, "A2": 20, "A3": 30}
    for code in (-191, -99, -91, -89, -1, 0, 12, 100, 112):
        assert calculate(f"=SUBTOTAL({code},A1:A3)", cells) == "#VALUE!"


def test_subtotal_and_aggregate_reject_3d_references() -> None:
    wb = Workbook()
    first = wb.active
    assert first is not None
    first.title = "Alpha"
    second = wb.create_sheet("Beta")
    for sheet, values in ((first, (10, 20, 30)), (second, (1, 2, 3))):
        for row, value in enumerate(values, start=1):
            sheet[f"A{row}"] = value

    def eval_on_beta(formula: str) -> Any:
        second["Z100"] = add_prefixes(formula)
        result = Engine(Workbook(), wb).calculate(second, 100, 26)
        return result.code if isinstance(result, ExcelError) else result

    for formula in (
        "=SUBTOTAL(9,Alpha:Beta!A1:A3)",
        "=SUBTOTAL(109,Alpha:Beta!A1:A3)",
        "=SUBTOTAL(2,Alpha:Beta!A1:A3)",
        "=SUBTOTAL(9,Alpha!A1:A3,Alpha:Beta!A1:A3)",
        "=AGGREGATE(9,4,Alpha:Beta!A1:A3)",
        "=AGGREGATE(9,6,Alpha:Beta!A1:A3)",
        "=AGGREGATE(14,4,Alpha:Beta!A1:A3,1)",
        "=AGGREGATE(14,6,Alpha:Beta!A1:A3,1)",
    ):
        assert eval_on_beta(formula) == "#VALUE!", formula

    # Separate single-sheet references across sheets are allowed.
    assert eval_on_beta("=SUBTOTAL(9,Alpha!A1:A3,Beta!A1:A3)") == 66
    assert eval_on_beta("=AGGREGATE(9,4,Alpha!A1:A3,Beta!A1:A3)") == 66


def test_aggregate_rounds_the_option_down() -> None:
    cells = {"A1": 10, "A2": 20}
    assert calculate("=AGGREGATE(9,-0.5,A1:A2)", cells) == "#VALUE!"
    assert calculate("=AGGREGATE(14,-0.5,A1:A2,1)", cells) == "#VALUE!"
    assert calculate("=AGGREGATE(9,-0.0000001,A1:A2)", cells) == 30
    assert calculate("=AGGREGATE(9,7.9,A1:A2)", cells) == 30


def test_aggregate_with_an_error_in_the_cell_of_k() -> None:
    cells = {"A1": 10, "A2": 20, "B1": "=NA()"}
    assert calculate("=AGGREGATE(14,6,A1:A2,B1)", cells) == "#VALUE!"
    assert calculate("=AGGREGATE(14,6,A1:A2,NA())", cells) == "#N/A"
    assert calculate("=AGGREGATE(14,6,A1:A2,B1+0)", cells) == "#N/A"


def test_aggregate_takes_a_calculated_array() -> None:
    cells = {"A1": "x", "A2": "y", "A3": "x", "A4": "x", "B1": 5, "B2": 1, "B3": 3, "B4": 8}
    assert calculate('=AGGREGATE(15,6,B1:B4/(A1:A4="x"),1)', cells) == 3
    assert calculate('=INDEX(B1:B4,AGGREGATE(15,6,ROW(A1:A4)/(A1:A4="x"),2))', cells) == 3
    assert calculate('=AGGREGATE(14,6,B1:B4/(A1:A4="x"),4)', cells) == "#NUM!"
    assert calculate('=AGGREGATE(14,4,B1:B4/(A1:A4="x"),1)', cells) == "#DIV/0!"
    assert calculate("=AGGREGATE(16,6,{1,2,3,4},0.5)") == 2.5
    # Hidden rows are skipped in a reference, but not once the array is a calculation.
    assert calculate("=AGGREGATE(14,3,B1:B4,1)", cells, hidden=(4,)) == 5
    assert calculate("=AGGREGATE(14,3,B1:B4*(B1:B4>0),1)", cells, hidden=(4,)) == 8


def test_lookup_takes_a_calculated_array() -> None:
    cells = {"A1": "x", "A2": "y", "A3": "x", "A4": "y", "B1": 5, "B2": 1, "B3": 3, "B4": 8}
    assert calculate('=LOOKUP(2,1/(A1:A4="x"),B1:B4)', cells) == 3
    assert calculate('=LOOKUP(2,1/((A1:A4="x")*(B1:B4>4)),B1:B4*10)', cells) == 50
    assert calculate('=LOOKUP(2,1/(A1:A4="z"),B1:B4)', cells) == "#N/A"
    assert calculate("=LOOKUP(2,1/(B1:B4>0),B1:B3+0)", cells) == "#N/A"
    assert calculate("=LOOKUP(9,A1:B4,B1:B4)", cells | {"A1": 1, "A2": 2, "A3": 3, "A4": 4}) == 8


def test_lookup_gives_the_error_of_its_key() -> None:
    cells = {"A1": 1, "A2": 2, "B1": 11, "B2": 22, "D1": "=1/0"}
    assert calculate("=LOOKUP(D1,1/(A1:A2>1),B1:B2)", cells) == "#DIV/0!"


def test_lookup_with_its_result_vector_left_out_between_commas() -> None:
    cells = {"A1": 1, "A2": 2, "B1": 11, "B2": 22}
    assert calculate("=LOOKUP(2,A1:A2,)", cells) == "#VALUE!"
    assert calculate("=LOOKUP(2,A1:B2,)", cells) == "#VALUE!"


def test_lookup_past_the_end_of_its_result_range_is_not_calculated() -> None:
    # Excel reads on below the range.
    with pytest.raises(UncalculableError):
        calculate("=LOOKUP(2,A1:A2,B1:B1)", {"A1": 1, "A2": 2, "B1": 11, "B2": 22})


def test_lookup_in_array_form_searches_the_longer_side() -> None:
    # Microsoft's own examples.
    assert calculate('=LOOKUP("C",{"a","b","c","d";1,2,3,4})') == 3
    assert calculate('=LOOKUP("bump",{"a",1;"b",2;"c",3})') == 2
    # A square array is searched in its first column, and the last column holds the results.
    cells = {"A1": 0, "B1": "a", "C1": 10, "A2": 50, "B2": "b", "C2": 20, "A3": 60, "C3": 30}
    assert calculate("=LOOKUP(57,A1:C3)", cells) == 20
    assert calculate("=LOOKUP(-1,A1:C3)", cells) == "#N/A"


def test_subtotal_skips_an_array_formula_that_calls_subtotal() -> None:
    cells = {"A1": 5, "A2": ArrayFormula("A2", "=SUM(SUBTOTAL(9,A1:A1)*{1,1})")}
    assert calculate("=SUBTOTAL(9,A1:A2)", cells) == 5


def test_offset_omitted_height_and_width_preserve_reference_size() -> None:
    cells = {"A1": 1, "B1": 2, "A2": 3, "B2": 4, "A3": 5, "B3": 6}
    # Omitted height (,,1) keeps reference height (3 rows -> A2:A4 = 3 + 5 + 0).
    assert calculate("=SUM(OFFSET(A1:B3,1,0,,1))", cells) == 8
    # Omitted width (2,) keeps reference width (2 cols -> B1:C2 = 2 + 4).
    assert calculate("=SUM(OFFSET(A1:B3,0,1,2,))", cells) == 6
    # Both height and width omitted (,,) keep full reference dimensions (3x2 -> B2:C4 = 4 + 6).
    assert calculate("=SUM(OFFSET(A1:B3,1,1,,))", cells) == 10
    # A blank cell reference is NOT an omitted argument: it evaluates to 0 -> #REF!.
    assert calculate("=SUM(OFFSET(A1:B3,1,0,C1,1))", cells) == "#REF!"
    assert calculate("=SUM(OFFSET(A1:B3,0,1,2,C1))", cells) == "#REF!"


def test_char_and_code_use_the_windows_1252_gaps_excel_uses() -> None:
    for code in (129, 141, 143, 144, 157):
        assert calculate(f"=CHAR({code})") == chr(code)
        assert calculate(f"=CODE(CHAR({code}))") == code
    assert calculate('=CODE("€")') == 128
    assert calculate('=CODE("中")') == 63


def test_unichar_gives_na_for_surrogates_and_noncharacters() -> None:
    for code in (0xD800, 0xDFFF, 0xFDD0, 0xFDEF, 0xFFFE, 0xFFFF, 0x1FFFE, 0x10FFFF):
        assert calculate(f"=UNICHAR({code})") == "#N/A"
    for code in (0xD7FF, 0xE000, 0xFDCF, 0xFDF0, 0xFFFD, 0x10000, 0x10FFFD):
        assert calculate(f"=UNICODE(UNICHAR({code}))") == code
    assert calculate("=UNICHAR(0)") == calculate("=UNICHAR(1114112)") == "#VALUE!"


def test_single_argument_engineering_functions_reject_a_second_argument() -> None:
    for formula in (
        '=BIN2DEC("101",4)',
        '=OCT2DEC("10",4)',
        '=HEX2DEC("A",4)',
        "=ERF.PRECISE(0,1)",
    ):
        with pytest.raises(UncalculableError):
            calculate(formula)
    assert calculate('=BIN2DEC("101")') == 5
    assert calculate('=OCT2DEC("10")') == 8
    assert calculate('=HEX2DEC("A")') == 10
    assert calculate("=ERF.PRECISE(1)") == pytest.approx(0.8427007929497149, rel=1e-12)
