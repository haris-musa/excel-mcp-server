"""Arguments left out between commas. The expected values were recorded from Excel."""

import pytest

from tests.test_calc_parity import calculate

CELLS = {
    "A1": 1,
    "B1": 2,
    "C1": 3,
    "D1": 0.1,
    "A2": 2,
    "B2": 1,
    "C2": 5,
    "D2": 0.2,
    "A3": 3,
    "B3": 4,
    "C3": 1,
    "D3": 0.3,
    "A4": 5,
    "B4": 3,
    "C4": 2,
    "D4": 0.4,
}


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=ACCRINT(43830,43930,44000,0.1,,2,1,TRUE)", 46.44808743169399),
        ("=ACCRINTM(43830,44000,0.1,,1)", 46.44808743169399),
        ("=BETA.DIST(0.5,2,3,TRUE,0,)", 0.6875),
        ("=BETA.INV(0.5,2,3,0,)", 0.3857275681323895),
        ("=BINOM.DIST.RANGE(10,0.5,3,)", 0.1171875),
        ("=CEILING.MATH(-5.5,,1)", -6),
        ("=DEC2BIN(5,)", "101"),
        ('=HEX2BIN("5",)', "101"),
        ("=FIXED(1234.5,,TRUE)", "1234.50"),
        ("=FLOOR.PRECISE(-5.5,)", -6),
        ("=ISO.CEILING(4.2,)", 5),
        ("=NETWORKDAYS.INTL(43830,43836,,A1:A2)", 5),
        ("=PERCENTRANK(A1:A4,3,)", 0.666),
        ("=PERCENTRANK.EXC(A1:A4,3,)", 0.6),
        ("=PROB(A1:A4,D1:D4,1,)", 0.1),
        ("=WEEKNUM(43830,)", 53),
        ("=WORKDAY.INTL(43830,2,,A1:A2)", 43832),
        ('=XLOOKUP(3,A1:A4,B1:B4,"no",0,)', 4),
        ("=XMATCH(4,{5,4,3,4,2,5,9},0,)", 2),
    ],
)
def test_an_optional_argument_left_out_takes_its_default(formula: str, expected: object) -> None:
    assert calculate(formula, CELLS) == _close(expected)


@pytest.mark.parametrize(
    "formula",
    [
        *("=WORKDAY(43830,,A1:A2)", "=EDATE(43830,)", "=MROUND(,2)", "=DELTA(,5)", "=ERF(,0.5)"),
        *("=BESSELJ(,0)", "=DEC2BIN(,8)", '=CONVERT(,"km2","m2")', '=COMPLEX(,1,"j")'),
        *("=LCM(,6)", "=MULTINOMIAL(,3,4)", '=IMSUM(,"2j")', '=IMSUB("1+i",)'),
        *("=FVSCHEDULE(100,)", "=SERIESSUM(2,1,,A1:A4)", "=CUMIPMT(0.05,,100,1,9,0)"),
        *("=PRICE(43830,46000,0.05,,100,2,1)", "=COUPNUM(43830,46000,,1)"),
        "=AMORLINC(1000,43830,44000,,1,0.1,1)",
    ],
)
def test_a_required_argument_of_a_toolpak_function_left_out_is_na(formula: str) -> None:
    assert calculate(formula, CELLS) == "#N/A"


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        *(("=COUNT(,2)", 2), ("=COUNT(1,)", 2), ("=PRODUCT(,2)", 2), ("=PRODUCT(3,)", 3)),
        *(("=LCM(4,6,)", 12), ('=IMPRODUCT("1+i",)', "1+i")),
        *(('=SUBSTITUTE("aaa","a","b",)', "#VALUE!"), ('=TEXT("Cafe",)', "Cafe")),
        *(("=SUM(INDEX(A1:C4,2,))", 8), ("=COLUMNS(INDEX(A1:C4,2,))", 3)),
        ("=REDUCE(,{2,3},LAMBDA(a,b,a*b))", 6),
        ("=SUM(SCAN(,{2,3},LAMBDA(a,b,a*b)))", 8),
    ],
)
def test_other_arguments_left_out(formula: str, expected: object) -> None:
    assert calculate(formula, CELLS) == expected


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        *(("=ROWS(OFFSET(A1:B3,1,0,,1))", 3), ("=COLUMNS(OFFSET(A1:B3,0,1,2,))", 2)),
        *(("=ROW(OFFSET(B3,,1,-2,-2))", 2), ("=SUM(OFFSET(B3,,1,-2,-2))", 11)),
        *(("=SUM(OFFSET(B3,1,,-2,-2))", 15), ("=SUM(OFFSET(B3,1,1,,-2))", 5)),
        *(("=SUM(OFFSET(B3,1,1,-2,))", 3), ("=SUM(OFFSET(A1,0,0,-2,1))", "#REF!")),
    ],
)
def test_offset_counts_a_negative_size_backwards(formula: str, expected: object) -> None:
    assert calculate(formula, CELLS) == expected


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=BINOM.DIST(500,1030,0.5,FALSE)", 0.0160632369828689),
        ("=BINOM.DIST(500,1030,0,TRUE)", 1),
        ("=BINOM.INV(1500,0.5,0.99999999999999)", 898),
        ("=BINOM.INV(10000,0.3,0.99999999999999)", 3354),
        ("=BINOM.INV(300,0.1,BINOM.DIST(30,300,0.1,TRUE))", 30),
        ("=BINOM.INV(1,0.0001,0.9998)", 0),
        ("=ODDLYIELD(44195,44196,44100,0.05,98,100,2,0)", 0),
        ("=BINOM.INV(1,0.5,0.4)", 0),
        ("=BINOM.DIST.RANGE(1500,0.5,740,760)", 0.41231676574819676),
        ("=ODDLPRICE(44166,44196,44100,0,0,100,2,0)", 100),
        ("=ODDLPRICE(44166,44196,44100,0.05,0.04,100,2,0)", 100.06621447028424),
        ("=ODDLYIELD(44166,44196,44100,0.05,98,100,2,0)", 0.291532088189862),
        ("=VDB(1000,100,5,0,1,0,TRUE)", 0),
        ("=AMORDEGRC(94029,40184,40420,0,0,0.45,1)", 41038),
        ("=AMORDEGRC(41528,40014,40180,4153,0,0.25,3)", 7083),
        ("=AMORDEGRC(1000,43830,44000,100,1,0.3,0)", 356),
    ],
)
def test_results_that_differed_from_excel(formula: str, expected: object) -> None:
    assert calculate(formula, CELLS) == _close(expected)


def _close(expected: object) -> object:
    return expected if isinstance(expected, str) else pytest.approx(expected, rel=1e-9)


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=LARGE(,1)", 0),
        ("=QUARTILE(,1)", 0),
        ("=PERCENTRANK(,1)", "#N/A"),
        ("=PERCENTRANK(,0)", 1),
        ('=PERCENTRANK.EXC(,"x")', "#VALUE!"),
        ("=PERCENTILE.EXC(,0.5)", 0),
        ("=QUARTILE.EXC(,2)", 0),
        ("=FILTER(,0,7)", "#VALUE!"),
        ("=SUM(SORTBY(,1))", 0),
        ("=SORTBY(,{1;2})", "#VALUE!"),
        ("=AGGREGATE(9,4,)", "#VALUE!"),
        ("=AGGREGATE(14,6,,1)", "#VALUE!"),
        ("=VLOOKUP(2,,2)", "#N/A"),
        ("=INDEX(,2)", "#VALUE!"),
        ("=XMATCH(2,)", "#VALUE!"),
        ("=SUMPRODUCT(1,)", "#VALUE!"),
        ("=COVAR({1,2,3},)", "#VALUE!"),
        ("=Z.TEST(,1)", "#DIV/0!"),
        ('=Z.TEST(,"x")', "#VALUE!"),
        ("=IRR(,)", "#VALUE!"),
        ("=SUMPRODUCT({1,2},)", "#VALUE!"),
        ("=ROWS(TAKE(,2))", "#VALUE!"),
        ("=SUM(HSTACK({1,2},))", "#VALUE!"),
    ],
)
def test_a_required_range_left_out(formula: str, expected: object) -> None:
    assert calculate(formula) == expected
