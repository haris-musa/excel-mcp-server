"""Securities with an odd first or last coupon period."""

import datetime as dt
from dataclasses import dataclass
from functools import cached_property

from excel_mcp.calc.costs import per_coupon
from excel_mcp.calc.functions.accrual import coupon_periods, grid_date
from excel_mcp.calc.functions.datetime import add_months, bond_days360, days360
from excel_mcp.calc.functions.financial import newton
from excel_mcp.calc.functions.helpers import require
from excel_mcp.calc.functions.securities import as_basis, as_date, end_of_month
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import Scalar, UncalculableError, to_int, to_number


@dataclass(frozen=True)
class OddFirst:
    """A security whose first coupon period starts at issue and ends at ``first_coupon``."""

    settlement: dt.date
    maturity: dt.date
    issue: dt.date
    first_coupon: dt.date
    rate: float
    redemption: float
    frequency: int
    basis: int

    def periods(self, start: dt.date, end: dt.date) -> float:
        return coupon_periods(self.first_coupon, start, end, self.frequency, self.basis)

    def price(self, yld: float) -> float:
        coupon = 100 * self.rate / self.frequency
        growth = 1 + yld / self.frequency
        until_first = self.periods(self.settlement, self.first_coupon)
        later = 0
        while grid_date(self.first_coupon, later + 1, self.frequency) <= self.maturity:
            later += 1
        first = coupon * self.periods(self.issue, self.first_coupon)
        total = (first + (0 if later else self.redemption)) / growth**until_first
        for k in range(1, later + 1):
            flow = coupon + (self.redemption if k == later else 0)
            total += flow / growth ** (until_first + k)
        return total - coupon * self.periods(self.issue, self.settlement)


def _odd_first(
    settlement: Scalar,
    maturity: Scalar,
    issue: Scalar,
    first_coupon: Scalar,
    rate: Scalar,
    redemption: Scalar,
    frequency: Scalar,
    basis: Scalar,
) -> OddFirst:
    dates = tuple(as_date(v) for v in (settlement, maturity, issue, first_coupon))
    freq, base = to_int(frequency), as_basis(basis)
    r, redeem = to_number(rate), to_number(redemption)
    require(
        dates[1] > dates[3] > dates[0] > dates[2] and r >= 0 and redeem > 0 and freq in (1, 2, 4)
    )
    after_first = 1
    while grid_date(dates[3], after_first, freq) < dates[1]:
        after_first += 1
    require(grid_date(dates[3], after_first, freq) == dates[1])  # maturity ends a coupon period
    if base in (2, 3) and dates[2] < grid_date(dates[3], -1, freq):
        raise UncalculableError("ODDF with a long first period in a 365-day basis")
    return OddFirst(dates[0], dates[1], dates[2], dates[3], r, redeem, freq, base)


@function("ODDFPRICE", kind="scalar", cost=per_coupon((0, 1, 2, 3), 7, 4))
def oddfprice(
    settlement: Scalar,
    maturity: Scalar,
    issue: Scalar,
    first_coupon: Scalar,
    rate: Scalar,
    yld: Scalar,
    redemption: Scalar,
    frequency: Scalar,
    basis: Scalar = 0,
) -> float:
    security = _odd_first(
        settlement, maturity, issue, first_coupon, rate, redemption, frequency, basis
    )
    y = to_number(yld)
    require(y >= 0)
    return security.price(y)


@function("ODDFYIELD", kind="scalar", cost=per_coupon((0, 1, 2, 3), 7, 4))
def oddfyield(
    settlement: Scalar,
    maturity: Scalar,
    issue: Scalar,
    first_coupon: Scalar,
    rate: Scalar,
    pr: Scalar,
    redemption: Scalar,
    frequency: Scalar,
    basis: Scalar = 0,
) -> float:
    security = _odd_first(
        settlement, maturity, issue, first_coupon, rate, redemption, frequency, basis
    )
    target = to_number(pr)
    require(target > 0)
    return newton(
        lambda y: security.price(y) - target,
        security.rate if security.rate > 0 else 0.05,
        -security.frequency,
    )


@dataclass(frozen=True)
class OddLast:
    """A security whose last coupon period runs from ``last_interest`` to maturity."""

    settlement: dt.date
    maturity: dt.date
    last_interest: dt.date
    rate: float
    redemption: float
    frequency: int
    basis: int

    @cached_property
    def schedule(self) -> list[tuple[dt.date, dt.date]]:
        """The coupon periods, as many as Excel counts back from maturity. Each starts where the
        one before ends, so after a short month they keep its day and may end before maturity."""
        month_end = self.maturity == end_of_month(self.maturity)
        periods, opening, counted = [], self.last_interest, self.maturity
        while counted > self.last_interest:
            closing = add_months(opening, 12 // self.frequency)
            periods.append((opening, closing))
            opening = closing
            counted = add_months(self.maturity, -len(periods) * 12 // self.frequency)
            if month_end:
                counted = end_of_month(counted)
        return periods

    def _days(self, start: dt.date, end: dt.date) -> int:
        if self.basis == 0:
            return bond_days360(start, end)
        if self.basis == 4:
            return days360(start, end, european=True)
        return (end - start).days

    def _period_days(self, start: dt.date, end: dt.date) -> int:
        if self.basis == 0:  # the last day of any month is the 30th
            months = (end.year - start.year) * 12 + end.month - start.month
            return months * 30 + _day_of_30(end) - _day_of_30(start)
        return self._days(start, end)

    def _owed(self) -> float:
        """The redemption and the last coupon. Days left after the last period belong to it."""
        opening, closing = self.schedule[-1]
        last = self._period_days(opening, self.maturity) / self._period_days(opening, closing)
        return self.redemption + (len(self.schedule) - 1 + last) * self.coupon

    def _accrued(self) -> float:
        past = sum(closing < self.settlement for _, closing in self.schedule[:-1])
        opening, closing = self.schedule[past]
        part = self._days(opening, self.settlement) / self._period_days(opening, closing)
        return (past + part) * self.coupon

    def _remaining(self) -> float:
        """The coupon periods from settlement to maturity, by which the price is discounted."""
        total = 0.0
        for opening, closing in self.schedule:
            first, last = max(self.settlement, opening), min(self.maturity, closing)
            if first < last:
                total += self._days(first, last) / self._period_days(opening, closing)
        return total

    @property
    def coupon(self) -> float:
        return 100 * self.rate / self.frequency

    def price(self, yld: float) -> float:
        if self.settlement > self.schedule[-1][1]:
            return self.redemption
        growth = 1 + self._remaining() * yld / self.frequency
        return self._owed() / growth - self._accrued()

    def yield_for(self, price: float) -> float:
        remaining = self._remaining()
        if remaining == 0:  # settled after the last period, or from the 30th to the 31st in 30/360
            return 0.0
        growth = self._owed() / (price + self._accrued())
        return (growth - 1) * self.frequency / remaining


def _day_of_30(date: dt.date) -> int:
    return 30 if date == end_of_month(date) else date.day


def _odd_last(
    settlement: Scalar,
    maturity: Scalar,
    last_interest: Scalar,
    rate: Scalar,
    redemption: Scalar,
    frequency: Scalar,
    basis: Scalar,
) -> OddLast:
    dates = tuple(as_date(v) for v in (settlement, maturity, last_interest))
    freq, base = to_int(frequency), as_basis(basis)
    r, redeem = to_number(rate), to_number(redemption)
    require(dates[1] > dates[0] > dates[2] and r >= 0 and redeem > 0 and freq in (1, 2, 4))
    return OddLast(dates[0], dates[1], dates[2], r, redeem, freq, base)


@function("ODDLPRICE", kind="scalar", cost=per_coupon((0, 1, 2), 6, 4))
def oddlprice(
    settlement: Scalar,
    maturity: Scalar,
    last_interest: Scalar,
    rate: Scalar,
    yld: Scalar,
    redemption: Scalar,
    frequency: Scalar,
    basis: Scalar = 0,
) -> float:
    security = _odd_last(settlement, maturity, last_interest, rate, redemption, frequency, basis)
    y = to_number(yld)
    require(y >= 0)
    return security.price(y)


@function("ODDLYIELD", kind="scalar", cost=per_coupon((0, 1, 2), 6, 4))
def oddlyield(
    settlement: Scalar,
    maturity: Scalar,
    last_interest: Scalar,
    rate: Scalar,
    pr: Scalar,
    redemption: Scalar,
    frequency: Scalar,
    basis: Scalar = 0,
) -> float:
    security = _odd_last(settlement, maturity, last_interest, rate, redemption, frequency, basis)
    target = to_number(pr)
    require(target > 0)
    return security.yield_for(target)
