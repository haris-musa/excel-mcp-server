import datetime as dt

import pytest
from openpyxl.styles.numbers import BUILTIN_FORMATS

from excel_mcp.errors import InvalidArgumentError, UnsafeFormulaError
from excel_mcp.operations.csv_values import typed_field
from excel_mcp.operations.spans import parse_span
from excel_mcp.refs import CellRange, parse_cell, parse_clamped_range, parse_range
from excel_mcp.values import parse_iso_date, to_cell, to_json, typed_value


@pytest.mark.parametrize(
    ("ref", "expected"),
    [
        ("B2", CellRange(2, 2, 2, 2)),
        ("a1:c3", CellRange(1, 1, 3, 3)),
        ("$A$1:$B$2", CellRange(1, 1, 2, 2)),
        ("C3:A1", CellRange(1, 1, 3, 3)),
        ("AA10", CellRange(10, 27, 10, 27)),
    ],
)
def test_parse_range(ref: str, expected: CellRange) -> None:
    assert parse_range(ref) == expected


@pytest.mark.parametrize("ref", ["", "A", "1:3", "A:A", "A0", "ZZZZ1", "Sheet1!A1", "A1:B"])
def test_parse_range_rejects_invalid_or_unbounded(ref: str) -> None:
    with pytest.raises(InvalidArgumentError):
        parse_range(ref)


def test_parse_cell_rejects_ranges() -> None:
    assert parse_cell("C7") == (7, 3)
    with pytest.raises(InvalidArgumentError, match="single cell"):
        parse_cell("A1:B2")


def test_cell_range_str() -> None:
    assert str(CellRange(1, 1, 1, 1)) == "A1"
    assert str(CellRange(2, 1, 10, 4)) == "A2:D10"


def test_dates_round_trip_as_iso_strings() -> None:
    assert to_cell("2026-01-31", ["Sheet1"]) == dt.date(2026, 1, 31)
    assert to_cell("2026-01-31T09:30:00", ["Sheet1"]) == dt.datetime(2026, 1, 31, 9, 30)
    assert to_json(dt.datetime(2026, 1, 31, 9, 30)) == "2026-01-31T09:30:00"


def test_invalid_date_is_an_argument_error() -> None:
    with pytest.raises(InvalidArgumentError, match="date"):
        to_cell("2026-13-45", ["Sheet1"])


ARABIC_INDIC = str.maketrans("0123456789", "".join(chr(0x0660 + i) for i in range(10)))
FULLWIDTH = str.maketrans("0123456789", "".join(chr(0xFF10 + i) for i in range(10)))
THAI = str.maketrans("0123456789", "".join(chr(0x0E50 + i) for i in range(10)))


@pytest.mark.parametrize(
    "text",
    [
        "2026-01-31".translate(ARABIC_INDIC),
        "2026-01-31".translate(FULLWIDTH),
        "2026-01-31T10:30".translate(ARABIC_INDIC),
        "2026-" + "01".translate(ARABIC_INDIC) + "-31",
    ],
)
def test_dates_in_other_digits_stay_text(text: str) -> None:
    assert to_cell(text, ["Sheet1"]) == text
    assert parse_iso_date(text) is None


# Excel's first date is 1900-01-01; an earlier one stays the text that was typed.
@pytest.mark.parametrize("text", ["1885-05-12", "1899-12-31", "1899-12-31T10:00:00"])
def test_dates_before_1900_stay_text(text: str) -> None:
    assert to_cell(text, ["Sheet1"]) == text
    assert typed_value(text, ["Sheet1"]) == (text, None)
    assert parse_iso_date(text) is None


def test_the_first_date_is_1900_01_01() -> None:
    first = dt.date(1900, 1, 1)
    assert to_cell("1900-01-01", ["Sheet1"]) == first
    assert to_cell("1900-01-01T00:00", ["Sheet1"]) == dt.datetime(1900, 1, 1)
    assert typed_value("1900-01-01", ["Sheet1"]) == (first, "yyyy-mm-dd")
    assert parse_iso_date("1900-01-01") == first


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("123".translate(ARABIC_INDIC), (123, None)),
        ("1,234.5".translate(ARABIC_INDIC), (1234.5, "#,##0.00")),
        ("50%".translate(ARABIC_INDIC), (0.5, "0%")),
        ("2026-01-31".translate(ARABIC_INDIC), (dt.date(2026, 1, 31), "yyyy-mm-dd")),
        ("1" + "5".translate(THAI), (15, None)),
        ("123".translate(FULLWIDTH), ("123".translate(FULLWIDTH), None)),
        ("50%".translate(FULLWIDTH), ("50%".translate(FULLWIDTH), None)),
        ("2026-01-31".translate(FULLWIDTH), ("2026-01-31".translate(FULLWIDTH), None)),
        (" x" + "1".translate(ARABIC_INDIC), (" x" + "1".translate(ARABIC_INDIC), None)),
    ],
)
def test_typing_reads_the_digits_excel_reads(text: str, expected: tuple[object, object]) -> None:
    assert typed_value(text, ["Sheet1"]) == expected


CURRENCY = BUILTIN_FORMATS[6]
CURRENCY_CENTS = BUILTIN_FORMATS[8]


# Each value and format as Excel stores them when the text is typed into a General cell.
@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("0.7%", (0.007, "0.00%")),  # the decimal typed, not 0.7 / 100 = 0.006999999999999999
        ("1.1%", (0.011, "0.00%")),
        ("0.07%", (0.0007, "0.00%")),
        ("12.345%", (0.12345, "0.00%")),
        ("5.%", (0.05, "0.00%")),
        ("12%", (0.12, "0%")),
        ("-0%", (0.0, "0%")),
        ("7 %", (0.07, "0%")),
        ("% 7", (0.07, "0%")),
        ("% -5", (-0.05, "0%")),
        ("1,234%", (12.34, "0%")),
        ("(5%)", (-0.05, "0%")),
        ("1,234.5", (1234.5, "#,##0.00")),
        ("1,234.", (1234.0, "#,##0.00")),
        ("1,234", (1234, "#,##0")),
        ("(1,234)", (-1234, "#,##0")),
        ("- 1,234", (-1234, "#,##0")),
        ("1e3", (1000.0, "0.00E+00")),
        ("1,234e2", (123400.0, "0.00E+00")),
        ("$1e3", (1000.0, "0.00E+00")),
        ("1e308", ("1e308", None)),
        ("1e-309", (0.0, "0.00E+00")),
        ("$5", (5, CURRENCY)),
        ("$ 5", (5, CURRENCY)),
        ("-$5", (-5, CURRENCY)),
        ("$-5", (-5, CURRENCY)),
        ("($5)", (-5, CURRENCY)),
        ("$(5)", (-5, CURRENCY)),
        ("$5.", (5.0, CURRENCY_CENTS)),
        ("($1,234.5)", (-1234.5, CURRENCY_CENTS)),
        ("(5)", (-5, None)),
        ("( 5 )", (-5, None)),
        ("1 1/2", (1.5, "# ?/?")),
        ("1 3/16", (1.1875, "# ??/??")),
        ("1 10/3", (4.333333333333334, "# ?/?")),
        ("(1 1/2)", (-1.5, "# ?/?")),
        ("1 1/2%", (0.015, "0.00%")),
        ("$1 1/2", (1.5, "# ?/?")),
    ],
)
def test_typing_reads_numbers_as_excel_does(text: str, expected: tuple[object, object]) -> None:
    assert typed_value(text, ["Sheet1"]) == expected


@pytest.mark.parametrize(
    "text", ["(-5)", "-(5)", "--5", "$5%", "5%$", "5$", "0.5%%", "1 234", "1,23", "1  1/2", "1 1/0"]
)
def test_typing_keeps_as_text_what_excel_keeps_as_text(text: str) -> None:
    assert typed_value(text, ["Sheet1"]) == (text, None)


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("123".translate(ARABIC_INDIC), (123, None)),
        ("2026-01-31".translate(ARABIC_INDIC), (dt.date(2026, 1, 31), "yyyy-mm-dd")),
        ("123".translate(FULLWIDTH), ("123".translate(FULLWIDTH), None)),
    ],
)
def test_csv_fields_read_the_digits_excel_reads(text: str, expected: tuple[object, object]) -> None:
    assert typed_field(text, ".", "ymd") == expected


def test_references_read_the_digits_excel_reads() -> None:
    assert parse_cell("B" + "12".translate(ARABIC_INDIC)) == (12, 2)
    assert parse_range("A1:C" + "3".translate(THAI)) == CellRange(1, 1, 3, 3)
    with pytest.raises(InvalidArgumentError, match="Invalid range"):
        parse_cell("B" + "12".translate(FULLWIDTH))


def test_plain_values_pass_through() -> None:
    for value in ["text", "00123", 42, 1.5, True, None]:
        assert to_cell(value, ["Sheet1"]) == value


def test_formulas_are_checked() -> None:
    assert to_cell("=SUM(A1:A2)", ["Sheet1"]) == "=SUM(A1:A2)"
    with pytest.raises(UnsafeFormulaError):
        to_cell('=WEBSERVICE("https://x")', ["Sheet1"])


@pytest.mark.parametrize(
    "text",
    [
        "1e999999999",
        "10e999999",
        "-10e999999",
        "10e-999999%",
        "1 " + "9" * 5000 + "/2",
        "1 " + "9" * 400 + "/1",
        "1 1/" + "9" * 5000,
        "9" * 400 + " 1/2",
    ],
)
def test_typing_keeps_absurd_magnitudes_as_text(text: str) -> None:
    # Far past Excel's range these stay text; they must not crash the
    # number reader with Decimal/int conversion errors.
    assert typed_value(text, ["Sheet1"]) == (text, None)


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("1 1/32767", (1 + 1 / 32767, "# ??/??")),
        ("1 1/32768", ("1 1/32768", None)),
        ("1 32767/7", (4682.0, "# ?/?")),
        ("1 32768/7", ("1 32768/7", None)),
        ("1 1/00002", (1.5, "# ?/?")),
        ("1 1/000002", ("1 1/000002", None)),
    ],
)
def test_typing_a_fraction_reads_parts_up_to_the_largest_excel_reads(
    text: str, expected: tuple[float | str, str | None]
) -> None:
    assert typed_value(text, ["Sheet1"]) == expected


def test_row_span_with_absurd_row_is_an_argument_error() -> None:
    with pytest.raises(InvalidArgumentError):
        parse_clamped_range("9" * 5000 + ":10", lambda: CellRange(1, 1, 5, 5))
    for span in ("9" * 5000, "1:" + "9" * 5000, "0" * 5000):
        with pytest.raises(InvalidArgumentError, match="outside the worksheet"):
            parse_span(span, "rows")
    assert parse_span("0" * 5000 + "3:0005", "rows") == (3, 5)
    assert parse_span("\u0660" * 7 + "\u0663", "rows") == (3, 3)
