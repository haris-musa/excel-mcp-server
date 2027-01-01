"""Quoted empty fields under merge_delimiters, and absurd row digit counts."""

import pytest
from openpyxl import Workbook

from excel_mcp import plain_refs
from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations.spans import parse_span
from excel_mcp.operations.text_split import text_to_columns
from excel_mcp.refs import CellRange


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ('x,"",y', ["x", "", "y"]),  # quoted empty keeps its column
        ('x,""', ["x", ""]),
        ('"",x', ["", "x"]),
        ("x,,y", ["x", "y"]),  # a bare gap still merges away
        ("x,", ["x"]),
    ],
)
def test_merge_delimiters_keeps_quoted_empty_fields(text: str, expected: list) -> None:
    sheet = Workbook().active
    sheet["A1"] = text
    text_to_columns(sheet, CellRange(1, 1, 1, 1), [","], None, '"', True, 100)
    assert [sheet.cell(1, col).value for col in range(1, len(expected) + 1)] == expected


def test_row_span_with_absurd_digit_count_is_invalid_argument() -> None:
    with pytest.raises(InvalidArgumentError):
        parse_span("9" * 5000, "rows")
    with pytest.raises(InvalidArgumentError):
        parse_span("1:" + "9" * 5000, "rows")
    assert parse_span("0003:0005", "rows") == (3, 5)


def test_row_span_with_absurd_leading_zeros() -> None:
    # int() counts leading zeros towards its digit limit, so these must be
    # normalised first instead of leaking its raw ValueError.
    with pytest.raises(InvalidArgumentError):  # row 0 is outside the worksheet
        parse_span("0" * 5000, "rows")
    assert parse_span("0" * 5000 + "1", "rows") == (1, 1)
    assert parse_span("0003:0005", "rows") == (3, 5)


def test_plain_reference_with_absurd_row_is_not_a_reference() -> None:
    assert plain_refs.topology("=A" + "9" * 5000 + "+1") is None
    assert plain_refs.topology("=A0001+1") == "=A1+1"
