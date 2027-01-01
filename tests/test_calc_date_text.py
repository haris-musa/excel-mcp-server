"""Dates and times in text. The expected values were recorded from Excel."""

import time

import pytest

from excel_mcp.calc.values import UncalculableError, parse_number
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
        *(
            ("6 PM", 64800),
            ("6:30 p", 66600),
            ("12 AM", 0),
            ("12:30  pm", 45000),
            ("0 PM", 43200),
            ("6 PM.", 64800),
        ),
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
        *("1:30.5.", "1:30:20.5.", "1:30.."),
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


@pytest.mark.parametrize(
    "text",
    [
        *(
            "5-Jan-2024 6 PM",
            "6 PM 5-Jan-2024",
            "5-Jan 6:30 p",
            "6 PM. 5-May-32",
            "0 PM31-Dec",
            "1 PM-10-DEC",
            "1:30 PM, 10-Dec-2024",
            "7:30.5:Dec",
        ),
        "1:30. 2024-12-15",  # Excel reads 2024 as a part of the second and 12-15 as a month
    ],
)
def test_a_time_next_to_a_date_excel_reads_by_region_is_not_guessed(text: str) -> None:
    with pytest.raises(UncalculableError, match="date"):
        parse_number(text)


@pytest.mark.parametrize(
    ("moment", "shown"),
    [
        *(("18:00:30.5", "0 18:0:31"), ("6:59:59.5", "0 6:59:59"), ("0:00:11.5", "0 0:0:11")),
        *((1.1427835648148148, "1 3:25:37"), (45657.999994212965, "1 0:0:0")),
        *((1.9999942129629629, "2 0:0:0"), (60.99999421180556, "29 23:59:59")),
    ],
)
def test_half_a_second_is_rounded_as_excel_does(moment: str | float, shown: str) -> None:
    parts = 'DAY(A1)&" "&HOUR(A1)&":"&MINUTE(A1)&":"&SECOND(A1)'
    assert calculate(f"={parts}", {"A1": moment}) == shown
    assert calculate('=TEXT(A1,"d h:m:s")', {"A1": moment}) == shown


@pytest.mark.parametrize("function", ["HOUR", "DAY"])
def test_the_last_half_second_excel_can_show_is_out_of_range(function: str) -> None:
    assert calculate(f"={function}(A1)", {"A1": 2958465.9999942128}) == "#NUM!"


def test_text_like_a_time_is_read_in_linear_time() -> None:
    texts = ["1:" + " " * 252 + "x", "1" + " :" * 126 + "x", "6 PM" + " " * 240 + "10-DECx"]
    started = time.perf_counter()
    for text in texts * 300:
        assert parse_number(text) is None
    assert time.perf_counter() - started < 2


def test_a_section_for_negative_numbers_shows_only_its_own_sign() -> None:
    assert calculate('=TEXT(-1.25,"[h]")') == "-30"
    assert calculate('=TEXT(-1.25,"[h];[h]")') == "30"
    assert calculate('=TEXT(-1.25,"[h];([h])")') == "(30)"
