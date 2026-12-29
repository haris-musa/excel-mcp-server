"""Financial functions: time value of money, cash-flow returns and depreciation."""

import math
from collections.abc import Callable
from itertools import pairwise

from excel_mcp.calc.costs import STEPS_PER_UNIT, cells, per_count
from excel_mcp.calc.functions.helpers import array_numbers, numbers
from excel_mcp.calc.functions.math import naive_sum
from excel_mcp.calc.operators import power
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import (
    DIV0,
    NUM,
    VALUE,
    FormulaError,
    Scalar,
    UncalculableError,
    Value,
    check_periods,
    scalar,
    to_int,
    to_number,
)


def _growth(rate: float, nper: float) -> float:
    return power(1 + rate, nper)


def _fv(rate: float, nper: float, pmt: float, pv: float, due: int) -> float:
    if rate == 0:
        return -(pv + pmt * nper)
    growth = _growth(rate, nper)
    return -(pv * growth + pmt * (1 + rate * due) * (growth - 1) / rate)


def _pmt(rate: float, nper: float, pv: float, fv: float, due: int) -> float:
    if nper == 0 or rate <= -1:
        raise FormulaError(NUM)
    if rate == 0:
        return -(pv + fv) / nper
    exponent = nper * math.log1p(rate)  # 1 + rate would lose the digits of a tiny rate
    shrink = math.expm1(-exponent)
    if shrink == 0:
        raise FormulaError(NUM)
    # Both forms are equal; the second has no product that can overflow or cancel out.
    whole = (pv + fv * math.exp(-exponent)) / shrink if exponent > 1 else (pv + fv) / shrink + fv
    return whole * rate / (1 + rate * due)


def _type(value: Scalar) -> int:
    return 1 if to_number(value) != 0 else 0


@function("FV", kind="scalar")
def fv(rate: Scalar, nper: Scalar, pmt: Scalar, pv: Scalar = 0, type_: Scalar = 0) -> float:
    return _fv(to_number(rate), to_number(nper), to_number(pmt), to_number(pv), _type(type_))


@function("PV", kind="scalar")
def pv(rate: Scalar, nper: Scalar, pmt: Scalar, fv: Scalar = 0, type_: Scalar = 0) -> float:
    r, n, payment, future, due = (
        to_number(rate),
        to_number(nper),
        to_number(pmt),
        to_number(fv),
        _type(type_),
    )
    if r == 0:
        return -(future + payment * n)
    growth = _growth(r, n)
    if growth == 0:
        raise FormulaError(DIV0)
    return -(future + payment * (1 + r * due) * (growth - 1) / r) / growth


@function("PMT", kind="scalar")
def pmt(rate: Scalar, nper: Scalar, pv: Scalar, fv: Scalar = 0, type_: Scalar = 0) -> float:
    return _pmt(to_number(rate), to_number(nper), to_number(pv), to_number(fv), _type(type_))


@function("NPER", kind="scalar")
def nper(rate: Scalar, pmt: Scalar, pv: Scalar, fv: Scalar = 0, type_: Scalar = 0) -> float:
    r, payment, present, future, due = (
        to_number(rate),
        to_number(pmt),
        to_number(pv),
        to_number(fv),
        _type(type_),
    )
    if r == 0:
        if payment == 0:
            raise FormulaError(DIV0)
        return -(present + future) / payment
    boost = payment * (1 + r * due)
    numerator, denominator = boost - future * r, boost + present * r
    if denominator == 0 or numerator / denominator <= 0 or r <= -1:
        raise FormulaError(NUM)
    if 1 + r == 1:
        raise FormulaError(DIV0)
    return math.log(numerator / denominator) / math.log(1 + r)


@function("RATE", kind="scalar")
def rate_(
    nper: Scalar,
    pmt: Scalar,
    pv: Scalar,
    fv: Scalar = 0,
    type_: Scalar = 0,
    guess: Scalar = 0.1,
) -> float:
    n, payment, present, future, due = (
        to_number(nper),
        to_number(pmt),
        to_number(pv),
        to_number(fv),
        _type(type_),
    )
    start = to_number(guess)
    if start <= -1:
        raise FormulaError(VALUE)

    def balance(r: float) -> float:
        if r == 0:
            return present + payment * n + future
        if abs(r) < 0.01:
            # (1 + r) ** n - 1 loses the rate to cancellation near zero, so the
            # search never settles on a zero or near-zero rate.
            exponent = n * math.log1p(r)
            # For long terms at negative rates, expm1 can round to -1.
            # Compute the growth factor independently to retain its precision.
            return (
                present * math.exp(exponent)
                + payment * (1 + r * due) * math.expm1(exponent) / r
                + future
            )
        growth = _growth(r, n)
        return present * growth + payment * (1 + r * due) * (growth - 1) / r + future

    def tolerance(r: float) -> float:  # a long loan grows past what a float keeps to 1e-7
        return 1e-7 * max(1.0, abs(_growth(r, n)))

    return _rate_search(balance, tolerance, start)


def _rate_search(
    balance: Callable[[float], float], tolerance: Callable[[float], float], guess: float
) -> float:
    """Excel's search for RATE: the secant method from the guess and 0.001 above it. It may pass
    through rates below -100% but does not end there, nor on the false root at -100%."""
    before, rate = guess, guess + 0.001
    balance_before, left = balance(before), balance(rate)
    for _ in range(203):  # where Excel gives up
        if abs(rate - before) < 1e-7 and abs(left) < tolerance(rate):
            if rate < -1 + 1e-7:
                break
            return rate
        if left == balance_before:
            break
        step = left * (rate - before) / (left - balance_before)
        before, balance_before = rate, left
        rate -= step
        left = balance(rate)
    raise FormulaError(NUM)


def newton(function_: Callable[[float], float], start: float, lowest: float = -1) -> float:
    """A root of ``function_`` above ``lowest`` by Newton's method; no convergence is #NUM!."""
    x = start
    for _ in range(100):
        step = 1e-7 * max(1.0, abs(x))
        y = function_(x)
        slope = (function_(x + step) - function_(x - step)) / (2 * step)
        if slope == 0:
            raise FormulaError(NUM)
        shifted = x - y / slope
        if shifted <= lowest:  # past the lowest possible rate: halve the way, which is no root yet
            x = (x + lowest) / 2
            continue
        if abs(shifted - x) < 1e-14 * max(1.0, abs(x)):
            return shifted
        x = shifted
    raise FormulaError(NUM)


@function("IPMT", kind="scalar")
def ipmt(
    rate: Scalar, per: Scalar, nper: Scalar, pv: Scalar, fv: Scalar = 0, type_: Scalar = 0
) -> float:
    return _interest(*_loan(rate, per, nper, pv, fv, type_))


@function("PPMT", kind="scalar")
def ppmt(
    rate: Scalar, per: Scalar, nper: Scalar, pv: Scalar, fv: Scalar = 0, type_: Scalar = 0
) -> float:
    return _principal(*_loan(rate, per, nper, pv, fv, type_))


def _loan(
    rate: Scalar, per: Scalar, nper: Scalar, pv: Scalar, fv: Scalar, type_: Scalar
) -> tuple[float, float, float, float, float, int]:
    r, p, n = to_number(rate), to_number(per), to_number(nper)
    if p < 1 or p >= n + 1:
        raise FormulaError(NUM)
    return r, p, n, to_number(pv), to_number(fv), _type(type_)


def _interest(r: float, per: float, n: float, present: float, future: float, due: int) -> float:
    if due and per == 1:
        return 0.0
    if r <= -1:
        raise FormulaError(NUM)
    if r == 0:
        return 0.0
    # The balance times the rate, rearranged so that no digits cancel at high rates.
    growth, remaining = math.log1p(r), n - per + 1
    owed = future * math.exp(-remaining * growth) * math.expm1((1 - per) * growth)
    owed -= present * math.expm1(-remaining * growth)
    return owed * r / (math.expm1(-n * growth) * (1 + r * due))


def _principal(r: float, per: float, n: float, present: float, future: float, due: int) -> float:
    if r <= -1 or r == 0 or (due and per == 1):
        return _pmt(r, n, present, future, due)
    growth = math.log1p(r)
    share = math.exp((per - 1 - n) * growth) / math.expm1(-n * growth)
    return (present + future) * r * share / (1 + r * due)


def _cumulative(
    rate: Scalar,
    nper: Scalar,
    pv: Scalar,
    start: Scalar,
    end: Scalar,
    type_: Scalar,
    portion: Callable[..., float],
) -> float:
    r, n, present = to_number(rate), to_number(nper), to_number(pv)
    first, last, kind = to_int(start), to_int(end), to_number(type_)
    if r <= 0 or n <= 0 or present <= 0 or first < 1 or last < first or last > n:
        raise FormulaError(NUM)
    check_periods(last)
    if kind not in (0, 1):
        raise FormulaError(NUM)
    return naive_sum(portion(r, p, n, present, 0.0, int(kind)) for p in range(first, last + 1))


@function("CUMIPMT", kind="scalar", cost=per_count(1, 0.5))
def cumipmt(
    rate: Scalar, nper: Scalar, pv: Scalar, start: Scalar, end: Scalar, type_: Scalar
) -> float:
    return _cumulative(rate, nper, pv, start, end, type_, _interest)


@function("CUMPRINC", kind="scalar", cost=per_count(1, 0.5))
def cumprinc(
    rate: Scalar, nper: Scalar, pv: Scalar, start: Scalar, end: Scalar, type_: Scalar
) -> float:
    return _cumulative(rate, nper, pv, start, end, type_, _principal)


@function("NPV")
def npv(rate: Value, *values: Value) -> float:
    r = to_number(scalar(rate))
    if r == -1:
        raise FormulaError(DIV0)
    return naive_sum(v / (1 + r) ** i for i, v in enumerate(numbers(values), start=1))


def _single_sign_change(flows: list[float]) -> bool:
    signs = [f > 0 for f in flows if f != 0]
    return sum(a != b for a, b in pairwise(signs)) == 1


def _discount_root(flows: list[float], times: list[float]) -> float:
    """The rate at which the flows have zero present value, given a single sign change."""
    if not _single_sign_change(flows):
        raise UncalculableError("IRR with several sign changes has no single answer")

    def value(rate: float) -> float:
        return naive_sum(f * (1 + rate) ** -t for f, t in zip(flows, times, strict=True))

    low, high = -0.999999999999, 1.0
    while value(high) * value(low) > 0:
        high = high * 2 + 1
        if high > 1e12:
            raise FormulaError(NUM)
    for _ in range(300):
        middle = (low + high) / 2
        if value(low) * value(middle) <= 0:
            high = middle
        else:
            low = middle
    return (low + high) / 2


@function("IRR", array=(0,), omitted={0: VALUE})
def irr(values: Value, guess: Value = 0.1) -> float:
    flows = array_numbers(values)
    if to_number(scalar(guess)) <= -1:
        raise FormulaError(VALUE)
    if not flows or not (any(f > 0 for f in flows) and any(f < 0 for f in flows)):
        raise FormulaError(NUM)
    return _discount_root(flows, [float(i) for i in range(len(flows))])


def _dated_flows(values: Value, dates: Value) -> tuple[list[float], list[float]]:
    flows = array_numbers(values)
    serials = array_numbers(dates)
    if len(flows) != len(serials):
        raise FormulaError(NUM)
    if any(int(s) < int(serials[0]) for s in serials):
        raise FormulaError(NUM)
    return flows, [(int(s) - int(serials[0])) / 365 for s in serials]


def _xirr_steps(values: Value, *_: Value) -> int:
    """The search evaluates the cash flows some hundreds of times."""
    return cells(values) * STEPS_PER_UNIT


@function("XIRR", cost=_xirr_steps)
def xirr(values: Value, dates: Value, guess: Value = 0.1) -> float:
    flows, times = _dated_flows(values, dates)
    if to_number(scalar(guess)) <= -1:
        raise FormulaError(NUM)
    if not (any(f > 0 for f in flows) and any(f < 0 for f in flows)):
        raise FormulaError(NUM)
    order = sorted(range(len(times)), key=lambda i: times[i])
    return _discount_root([flows[i] for i in order], [times[i] for i in order])


@function("XNPV")
def xnpv(rate: Value, values: Value, dates: Value) -> float:
    r = to_number(scalar(rate))
    flows, times = _dated_flows(values, dates)
    if r <= 0:
        raise FormulaError(NUM)
    return naive_sum(f / (1 + r) ** t for f, t in zip(flows, times, strict=True))


@function("MIRR", array=(0,), omitted={0: VALUE})
def mirr(values: Value, finance_rate: Value, reinvest_rate: Value) -> float:
    flows = array_numbers(values)
    finance, reinvest = to_number(scalar(finance_rate)), to_number(scalar(reinvest_rate))
    n = len(flows)
    positives = [f if f > 0 else 0.0 for f in flows]
    negatives = [f if f < 0 else 0.0 for f in flows]
    if reinvest == -1 or (finance == -1 and any(negatives[1:])):
        raise FormulaError(DIV0)
    future = naive_sum(p * (1 + reinvest) ** (n - 1 - i) for i, p in enumerate(positives))
    present = naive_sum(m / (1 + finance) ** i for i, m in enumerate(negatives) if m)
    if present == 0:
        raise FormulaError(DIV0)
    ratio, periods = future / -present, n - 1
    if periods == 0:
        raise FormulaError(DIV0)
    if ratio < 0 and periods % 2 == 0:
        raise FormulaError(NUM)
    return math.copysign(abs(ratio) ** (1 / periods), ratio) - 1


@function("FVSCHEDULE")
def fvschedule(principal: Value, schedule: Value) -> float:
    total = to_number(scalar(principal))
    for rate in numbers([schedule]):
        total *= 1 + rate
    return total


@function("EFFECT", kind="scalar")
def effect(nominal: Scalar, periods: Scalar) -> float:
    r, n = to_number(nominal), to_int(periods)
    if r <= 0 or n < 1:
        raise FormulaError(NUM)
    return (1 + r / n) ** n - 1


@function("NOMINAL", kind="scalar")
def nominal(effective: Scalar, periods: Scalar) -> float:
    r, n = to_number(effective), to_int(periods)
    if r <= 0 or n < 1:
        raise FormulaError(NUM)
    return n * ((1 + r) ** (1 / n) - 1)


@function("PDURATION", kind="scalar")
def pduration(rate: Scalar, pv: Scalar, fv: Scalar) -> float:
    r, present, future = to_number(rate), to_number(pv), to_number(fv)
    if r <= 0 or present <= 0 or future <= 0:
        raise FormulaError(NUM)
    return (math.log(future) - math.log(present)) / math.log(1 + r)


@function("RRI", kind="scalar")
def rri(nper: Scalar, pv: Scalar, fv: Scalar) -> float:
    n, present, future = to_number(nper), to_number(pv), to_number(fv)
    if n <= 0 or present == 0:
        raise FormulaError(NUM)
    ratio = future / present
    if ratio < 0:
        raise FormulaError(NUM)
    return ratio ** (1 / n) - 1


@function("ISPMT", kind="scalar")
def ispmt(rate: Scalar, per: Scalar, nper: Scalar, pv: Scalar) -> float:
    r, p, n, present = to_number(rate), to_number(per), to_number(nper), to_number(pv)
    if n == 0:
        raise FormulaError(DIV0)
    return -present * r * (1 - p / n)


def _fraction_digits(fraction: Scalar) -> tuple[int, int]:
    n = to_int(fraction)
    if n < 0:
        raise FormulaError(NUM)
    if n == 0:
        raise FormulaError(DIV0)
    return n, math.ceil(math.log10(n))


@function("DOLLARDE", kind="scalar")
def dollarde(fractional_dollar: Scalar, fraction: Scalar) -> float:
    n, digits = _fraction_digits(fraction)
    value = to_number(fractional_dollar)
    whole = math.trunc(value)
    return whole + (value - whole) * 10**digits / n


@function("DOLLARFR", kind="scalar")
def dollarfr(decimal_dollar: Scalar, fraction: Scalar) -> float:
    n, digits = _fraction_digits(fraction)
    value = to_number(decimal_dollar)
    whole = math.trunc(value)
    return whole + (value - whole) * n / 10**digits
