"""Discrete distributions: hypergeometric, negative binomial, binomial inverse and range."""

import math
from collections.abc import Iterator

from excel_mcp.calc.costs import magnitude, per_count
from excel_mcp.calc.functions.continuous import require
from excel_mcp.calc.functions.distributions import binomial_masses
from excel_mcp.calc.functions.helpers import OMITTED, Omitted, as_grid
from excel_mcp.calc.functions.math import naive_sum
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import (
    NA,
    VALUE,
    ExcelError,
    FormulaError,
    Scalar,
    UncalculableError,
    Value,
    check_periods,
    is_number,
    to_bool,
    to_int,
    to_number,
)

MAX_POPULATION = 10_000


@function("HYPGEOM.DIST", kind="scalar", cost=per_count(1, 4))
def hypgeom_dist(
    sample_successes: Scalar,
    sample_size: Scalar,
    population_successes: Scalar,
    population_size: Scalar,
    cumulative: Scalar,
) -> float:
    s, n, big_s, big_n = (
        to_int(v) for v in (sample_successes, sample_size, population_successes, population_size)
    )
    cdf = to_bool(cumulative)
    require(s >= 0 and 0 <= n <= big_n and 0 <= big_s <= big_n and big_n > 0)
    if big_n > MAX_POPULATION:
        raise UncalculableError("HYPGEOM.DIST of a large population")
    first, last = max(0, n - big_n + big_s), min(n, big_s)

    total = math.comb(big_n, n)
    if not cdf:
        if not first <= s <= last:
            return 0.0
        return math.comb(big_s, s) * math.comb(big_n - big_s, n - s) / total
    return naive_sum(_masses(big_n, big_s, n, first, min(s, last), total))


def _masses(big_n: int, big_s: int, n: int, first: int, last: int, total: int) -> Iterator[float]:
    """The probabilities of first..last successes, with the binomial coefficients updated by
    one exact step each instead of computed afresh."""
    others = big_n - big_s
    chosen, rest = math.comb(big_s, first), math.comb(others, n - first)
    for i in range(first, last + 1):
        yield chosen * rest / total
        chosen = chosen * (big_s - i) // (i + 1)
        rest = rest * (n - i) // (others - n + i + 1)


@function("HYPGEOMDIST", kind="scalar", cost=per_count(1, 4))
def hypgeomdist(
    sample_successes: Scalar,
    sample_size: Scalar,
    population_successes: Scalar,
    population_size: Scalar,
) -> float:
    return hypgeom_dist(sample_successes, sample_size, population_successes, population_size, False)


def _negative_binomial_steps(failures: Scalar, successes: Scalar, *_: Scalar) -> int:
    return 1 + int(magnitude(failures) + magnitude(successes))


@function("NEGBINOM.DIST", kind="scalar", cost=_negative_binomial_steps)
def negbinom_dist(failures: Scalar, successes: Scalar, p: Scalar, cumulative: Scalar) -> float:
    f, s, probability = to_int(failures), to_int(successes), to_number(p)
    cdf = to_bool(cumulative)
    require(f >= 0 and s >= 1 and 0 < probability < 1)
    check_periods(f + s)

    def mass(i: int) -> float:
        return math.comb(i + s - 1, s - 1) * probability**s * (1 - probability) ** i

    return naive_sum(mass(i) for i in range(f + 1)) if cdf else mass(f)


@function("NEGBINOMDIST", kind="scalar", cost=_negative_binomial_steps)
def negbinomdist(failures: Scalar, successes: Scalar, p: Scalar) -> float:
    return negbinom_dist(failures, successes, p, False)


@function("BINOM.INV", "CRITBINOM", kind="scalar", cost=per_count(0, 2))
def binom_inv(trials: Scalar, p: Scalar, alpha: Scalar) -> float:
    n, probability, target = to_int(trials), to_number(p), to_number(alpha)
    require(n >= 0 and 0 < probability < 1 and 0 < target < 1)
    check_periods(n)
    none = next(binomial_masses(0, 0, n, probability))
    if none == target:  # Excel compares strictly at 0 successes only
        return 1.0
    total = 0.0
    if target < 0.999:
        for k, mass in enumerate(binomial_masses(0, n, n, probability)):
            total += mass
            if total >= target:
                return float(k)
    # Near 1 a sum from below loses the small probabilities that decide the answer.
    total = 0.0
    for above, mass in enumerate(reversed([*binomial_masses(0, n, n, probability)])):
        total += mass
        if total > 1 - target:
            return float(n - above)
    return 0.0


@function("BINOM.DIST.RANGE", kind="scalar", cost=per_count(0, 2), omitted={3: OMITTED})
def binom_dist_range(
    trials: Scalar, p: Scalar, low: Scalar, high: Scalar | Omitted = OMITTED
) -> float:
    n, probability, first = to_int(trials), to_number(p), to_int(low)
    last = first if isinstance(high, Omitted) else to_int(high)
    require(n >= 0 and 0 <= probability <= 1 and 0 <= first <= last <= n)
    check_periods(n)
    return naive_sum(binomial_masses(first, last, n, probability))


@function("PROB", array=(0, 1), omitted={0: VALUE, 1: VALUE, 3: OMITTED})
def prob(
    x_range: Value, probabilities: Value, lower: Scalar, upper: Scalar | Omitted = OMITTED
) -> float:
    xs, ps = as_grid(x_range).flat(), as_grid(probabilities).flat()
    if len(xs) != len(ps):
        raise FormulaError(NA)
    for value in (*xs, *ps):
        if isinstance(value, ExcelError):
            raise FormulaError(value)
    weights = [float(w) if is_number(w) else 0.0 for w in ps]  # pyright: ignore[reportArgumentType]
    low = to_number(lower)
    high = low if isinstance(upper, Omitted) else to_number(upper)
    require(-5e-16 <= sum(weights) - 1 <= 5e-15)  # the slack Excel allows around a total of 1
    return naive_sum(
        w
        for x, w in zip(xs, weights, strict=True)
        if is_number(x) and low <= x <= high  # pyright: ignore[reportOperatorIssue]
    )
