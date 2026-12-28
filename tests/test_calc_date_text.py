"""DATEVALUE and TIMEVALUE read text only: Excel refuses a number, so also a real date."""

import pytest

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
