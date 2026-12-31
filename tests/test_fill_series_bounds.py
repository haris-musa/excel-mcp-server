"""Fill Series bounds: a stop the seed already passes, the sheet edge, non-finite steps."""

import datetime as dt
import math

import pytest
from openpyxl import Workbook

from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations.fill import fill_range
from excel_mcp.refs import parse_range


def fill(seed, series, step, stop, area="A1", direction="down", cell="A1"):
    workbook = Workbook()
    sheet = workbook.active
    sheet[cell] = seed
    return fill_range(sheet, parse_range(area), direction, series, step, stop, "day", 1000)


@pytest.mark.parametrize("step", [math.nan, math.inf, -math.inf])
def test_a_non_finite_step_is_a_clear_error(step: float) -> None:
    with pytest.raises(InvalidArgumentError, match="finite"):
        fill(dt.date(2026, 1, 1), "date", step, "2026-02-01")
    with pytest.raises(InvalidArgumentError, match="finite"):
        fill(1, "linear", step, 100)


@pytest.mark.parametrize(
    ("seed", "step", "stop"),
    [(10, 1, 5), (10, -1, 20), (10, 0, 5), (10, 1, 10)],
)
def test_a_stop_the_seed_already_passes_leaves_nothing_to_fill(seed, step, stop) -> None:
    with pytest.raises(InvalidArgumentError, match="nothing to fill"):
        fill(seed, "linear", step, stop)


def test_a_series_past_the_last_row_is_refused_not_truncated() -> None:
    with pytest.raises(InvalidArgumentError, match="last row"):
        fill(1, "linear", 1, 5, area="A1048575", cell="A1048575")


def test_a_series_past_the_last_column_is_refused_not_truncated() -> None:
    with pytest.raises(InvalidArgumentError, match="last column"):
        fill(1, "linear", 1, 5, area="XFD1", direction="right", cell="XFD1")


def test_a_series_that_exactly_reaches_the_edge_still_fills() -> None:
    assert str(fill(1, "linear", 1, 2, area="A1048575", cell="A1048575")) == "A1048575:A1048576"
