"""Dates and times in text. The expected values were recorded from Excel."""

import pytest

from excel_mcp.calc.values import parse_number
from tests.test_calc_parity import calculate


@pytest.mark.parametrize("function", ["DATEVALUE", "TIMEVALUE"])
@pytest.mark.parametrize("value", [45292, 45292.75, 0.5, True, None, "366699", " 0.5 ", "5%"])
def test_a_number_is_not_the_text_of_a_date_or_time(function: str, value: object) -> None:
    assert calculate(f"={function}(A1)", {"A1": value}) == "#VALUE!"


def test_the_text_of_a_date_or_time_is_read() -> None:
    cells = {"A1": "2024-01-01 18:00", "A2": 45292.75}
    assert calculate("=DATEVALUE(A1)", cells) == 45292
    assert calculate("=TIMEVALUE(A1)", cells) == 0.75
    assert calculate('=DATEVALUE(TEXT(A2,"yyyy-mm-dd"))', cells) == 45292
    assert calculate('=IFERROR(DATEVALUE(A2),"not text")', cells) == "not text"
    assert calculate("=DATEVALUE(1/0)") == "#DIV/0!"


@pytest.mark.parametrize(
    ("text", "seconds"),
    [
        *(("6:5", 21900), ("1:2:3", 3723), ("24:00", 86400), ("25:30", 91800), ("1:", 3600)),
        *(("12:60", 46800), ("0:9999", 599940), ("1:30:75", 5475), ("9999:59", 35999940)),
        *(("30:15.5", 1815.5), ("18:00:30.5", 64830.5), ("1:30:15.", 5415), ("1:15.", 4500)),
        *(("0:0:0.0005", 0.001), ("0:0:0.0004999", 0), ("0:0:59.9999", 60)),
        *(("6 PM", 64800), ("6:30 p", 66600), ("12 AM", 0), ("12:30  pm", 45000), ("0 PM", 43200)),
        *(("13:30.5 PM", 44010.5), ("1 : 30", 5400), (" 1:30 ", 5400)),
    ],
)
def test_a_time_in_text_is_the_part_of_a_day_excel_reads(text: str, seconds: float) -> None:
    assert parse_number(text) == pytest.approx(seconds / 86400, rel=1e-15, abs=0)


@pytest.mark.parametrize(
    "text",
    [
        *("24:60", "0:60:60", "007:00", "1:059", "10000:00", "1::30", ":30", "1:30:15:2", "-1:30"),
        *("13 PM", "13:00 AM", "6:60 PM", "6:30PM", "6: PM", "6:30. PM", "6.5 PM", "6 A.M."),
        *("6:30\u00a0PM", "\t6:30", "6:30\n", "6:30 x", "6:30" + " " * 252),
    ],
)
def test_a_time_excel_does_not_read_is_no_number(text: str) -> None:
    assert parse_number(text) is None


@pytest.mark.parametrize(
    ("text", "serial"),
    [
        *(("2024/3/5", 45356), ("2024-3/5", 45356), ("2024 / 3 / 5", 45356)),
        *(("2024-01-01 24:00", 45293), ("2024-1-1  6 PM", 45292.75), ("6 PM 2024/1/1", 45292.75)),
        ("9999-12-31 24:00", 2958466),
    ],
)
def test_a_date_written_year_first_is_read_with_its_time(text: str, serial: float) -> None:
    assert parse_number(text) == serial


@pytest.mark.parametrize(
    ("criterion", "total"),
    [("<>5", 62), ("=5", 35), ("5", 35), ("<>6 PM", 55), ("6 PM", 24), ("<>x", 59)],
)
def test_not_equal_to_a_number_leaves_out_the_number_only(criterion: str, total: int) -> None:
    values = (5, "5", "x", 0.75, "6 PM", " 5 ")
    cells = {f"A{row}": value for row, value in enumerate(values, start=1)}
    cells |= {f"B{row}": 2 ** (row - 1) for row in range(1, 7)}
    assert calculate(f'=SUMIF(A1:A6,"{criterion}",B1:B6)', cells) == total
    database = {"A9": "v", "B9": "n", "D9": "v", "D10": criterion if criterion != "5" else "=5"}
    moved = {f"{cell[0]}{int(cell[1:]) + 9}": value for cell, value in cells.items()}
    assert calculate('=DSUM(A9:B15,"n",D9:D10)', moved | database) == total
