"""Math and trigonometry functions."""

import math
import operator
from collections.abc import Callable, Iterable, Sequence
from decimal import ROUND_DOWN, ROUND_HALF_UP, ROUND_UP, Decimal
from functools import reduce

from excel_mcp.calc.functions.helpers import aligned, as_grid, numbers, selected_numbers
from excel_mcp.calc.operators import apply_binary, elementwise
from excel_mcp.calc.registry import function
from excel_mcp.calc.values import (
    DIV0,
    NA,
    NUM,
    VALUE,
    ExcelError,
    FormulaError,
    RefGrid,
    Scalar,
    UncalculableError,
    Value,
    flush,
    is_number,
    single_cell,
    to_int,
    to_number,
)
from excel_mcp.calc.whole import WholeArray

# Excel gives #NUM! for MOD when the quotient reaches this size.
_MOD_RATIO_LIMIT = 1.1259e12
# Counting functions take arguments below 2**31 - 1; GCD and LCM take whole numbers up to 2**53.
_COUNT_LIMIT = 2**31 - 1
_WHOLE_LIMIT = 2**53
# SIN, COS and TAN refuse arguments from 2**27 on; SINH and COSH where EXP overflows.
_ANGLE_LIMIT = 2**27
_SINH_LIMIT = 709.7827128933849


def naive_sum(values: Iterable[float]) -> float:
    """Add in order without compensation, as Excel does."""
    return reduce(operator.add, values, 0.0)


def sum_and_count(args: Sequence[Value]) -> tuple[float, int]:
    """The sum and the count of the numbers, all lines of whole columns included."""
    shown = [arg.with_edge() if isinstance(arg, WholeArray) else arg for arg in args]
    values = numbers(shown)
    total, count, largest = naive_sum(values), len(values), 0.0
    for arg in shown:
        if isinstance(arg, WholeArray):
            repeated = selected_numbers(arg.edge)
            count += len(repeated) * arg.unheld
            total += sum(repeated) * arg.unheld
            largest += sum(map(abs, repeated)) * arg.unheld
    if largest and not _adds_exactly(values, largest):
        raise UncalculableError("rounding of a sum over whole rows or columns")
    return total, count


def _adds_exactly(values: list[float], repeated: float) -> bool:
    """Whether the numbers and multiples of them have the same sum in any order."""
    return (
        all(value.is_integer() for value in values)
        and sum(map(abs, values)) + repeated < _WHOLE_LIMIT
    )


def snap(quotient: float) -> float:
    """Round a quotient to the 15 significant digits Excel works on.

    Floating-point division leaves 0.3 / 0.1 at 2.9999999999999996, which would floor to
    2 multiples where Excel counts 3.
    """
    return float(f"{quotient:.15g}")


def round_to(number: float, digits: float, rounding: str) -> float:
    """Round like Excel, which works on the 15 significant digits it displays."""
    places = int(digits)
    if places > 300:
        return number
    exact = Decimal(f"{number:.15g}").scaleb(places)
    return float(exact.to_integral_value(rounding=rounding).scaleb(-places))


@function("SUM")
def sum_(*args: Value) -> float:
    return sum_and_count(args)[0]


@function("PRODUCT")
def product(*args: Value) -> float:
    values = numbers([arg for arg in args if arg is not None])  # without those left out
    return flush(math.prod(values)) if values else 0.0


@function("MIN")
def minimum(*args: Value) -> float:
    return min(numbers(args), default=0.0)


@function("MAX")
def maximum(*args: Value) -> float:
    return max(numbers(args), default=0.0)


@function("SUMSQ")
def sumsq(*args: Value) -> float:
    return naive_sum(v * v for v in numbers(args))


def _product(*items: Scalar) -> Scalar:
    return flush(math.prod(float(i) if is_number(i) else 0.0 for i in items))


@function("SUMPRODUCT", array=True, omitted=dict.fromkeys(range(255), VALUE))
def sumproduct(*arrays: Value) -> float:
    grids = [as_grid(a) for a in arrays]
    first = grids[0]
    if any(g.total_rows != first.total_rows or g.total_cols != first.total_cols for g in grids):
        raise FormulaError(VALUE)
    if any(isinstance(a, RefGrid) and single_cell(a) is None for a in arrays):
        raise FormulaError(VALUE)  # though blank cells of a larger range are 0
    for grid in grids:
        numbers([grid.with_edge() if isinstance(grid, WholeArray) else grid])  # raises its errors
    if any(
        isinstance(g, WholeArray) or (g.height, g.width) != (first.height, first.width)
        for g in grids
    ):
        return sum_(elementwise(_product, *grids))
    return naive_sum(map(_product, *(g.flat() for g in grids)))  # pyright: ignore[reportArgumentType]


@function("ROUND", kind="scalar")
def round_(number: Scalar, digits: Scalar) -> float:
    return round_to(to_number(number), to_number(digits), ROUND_HALF_UP)


@function("ROUNDUP", kind="scalar")
def roundup(number: Scalar, digits: Scalar) -> float:
    return round_to(to_number(number), to_number(digits), ROUND_UP)


@function("ROUNDDOWN", kind="scalar")
def rounddown(number: Scalar, digits: Scalar) -> float:
    return round_to(to_number(number), to_number(digits), ROUND_DOWN)


@function("TRUNC", kind="scalar")
def trunc(number: Scalar, digits: Scalar = 0) -> float:
    return round_to(to_number(number), to_number(digits), ROUND_DOWN)


@function("INT", kind="scalar")
def int_(number: Scalar) -> float:
    return float(math.floor(to_number(number)))


@function("MOD", kind="scalar")
def mod(number: Scalar, divisor: Scalar) -> float:
    n, d = to_number(number), to_number(divisor)
    if d == 0:
        raise FormulaError(DIV0)
    if abs(n / d) >= _MOD_RATIO_LIMIT:
        raise FormulaError(NUM)
    remainder = math.fmod(n, d)
    return remainder + d if remainder and (remainder < 0) != (d < 0) else remainder


@function("QUOTIENT", kind="scalar")
def quotient(number: Scalar, divisor: Scalar) -> float:
    n, d = to_number(number), to_number(divisor)
    if d == 0:
        raise FormulaError(DIV0)
    return float(math.trunc(n / d))


@function("ABS", kind="scalar")
def abs_(number: Scalar) -> float:
    return abs(to_number(number))


@function("SIGN", kind="scalar")
def sign(number: Scalar) -> float:
    n = to_number(number)
    return float((n > 0) - (n < 0))


@function("SQRT", kind="scalar")
def sqrt(number: Scalar) -> float:
    n = to_number(number)
    if n < 0:
        raise FormulaError(NUM)
    return math.sqrt(n)


@function("POWER", kind="scalar")
def power(number: Scalar, exponent: Scalar) -> Scalar:
    return apply_binary("^", number, exponent)


@function("EXP", kind="scalar")
def exp(number: Scalar) -> float:
    return math.exp(to_number(number))


@function("LN", kind="scalar")
def ln(number: Scalar) -> float:
    n = to_number(number)
    if n <= 0:
        raise FormulaError(NUM)
    return math.log(n)


@function("LOG10", kind="scalar")
def log10(number: Scalar) -> float:
    n = to_number(number)
    if n <= 0:
        raise FormulaError(NUM)
    return math.log10(n)


@function("LOG", kind="scalar")
def log(number: Scalar, base: Scalar = 10) -> float:
    n, b = to_number(number), to_number(base)
    if n <= 0 or b <= 0:
        raise FormulaError(NUM)
    if b == 1:
        raise FormulaError(DIV0)
    return math.log(n) / math.log(b)


@function("PI")
def pi() -> float:
    return math.pi


@function("CEILING", kind="scalar")
def ceiling(number: Scalar, significance: Scalar) -> float:
    n, s = to_number(number), to_number(significance)
    if s == 0:
        return 0.0
    if n > 0 > s:
        raise FormulaError(NUM)
    return math.ceil(snap(n / s)) * s


@function("FLOOR", kind="scalar")
def floor(number: Scalar, significance: Scalar) -> float:
    n, s = to_number(number), to_number(significance)
    if s == 0:
        raise FormulaError(DIV0)
    if n > 0 > s:
        raise FormulaError(NUM)
    return math.floor(snap(n / s)) * s


@function("MROUND", kind="scalar")
def mround(number: Scalar, multiple: Scalar) -> float:
    n, m = to_number(number), to_number(multiple)
    if m == 0:
        return 0.0
    if n * m < 0:
        raise FormulaError(NUM)
    # Excel rounds the quotient to 14 decimal places before rounding half up, so 2.05/0.1
    # (20.499999999999996) goes up to 21 but 0.2835/0.003 (94.49999999999999) stays at 94.
    return math.copysign(math.floor(round(abs(n / m), 14) + 0.5), m) * abs(m)


@function("EVEN", kind="scalar")
def even(number: Scalar) -> float:
    n = to_number(number)
    return math.copysign(math.ceil(abs(n) / 2) * 2, n)


@function("ODD", kind="scalar")
def odd(number: Scalar) -> float:
    n = to_number(number)
    return math.copysign(math.ceil((abs(n) - 1) / 2) * 2 + 1, n)


@function("FACT", kind="scalar")
def fact(number: Scalar) -> float:
    n = to_int(number)
    if n < 0 or n > 170:
        raise FormulaError(NUM)
    return float(math.factorial(n))


@function("COMBIN", kind="scalar")
def combin(number: Scalar, chosen: Scalar) -> float:
    n, k = to_int(number), to_int(chosen)
    # Past 1030 chosen items the result exceeds the largest number, and computing it is slow.
    if n < 0 or k < 0 or k > n or n >= _COUNT_LIMIT or min(k, n - k) > 1030:
        raise FormulaError(NUM)
    return float(math.comb(n, k))


@function("PERMUT", kind="scalar")
def permut(number: Scalar, chosen: Scalar) -> float:
    n, k = to_int(number), to_int(chosen)
    if n < 0 or k < 0 or k > n or n >= _COUNT_LIMIT or k > 170:
        raise FormulaError(NUM)
    return float(math.perm(n, k))


def _integers(args: tuple[Value, ...]) -> list[int]:
    values = [int(v) for v in numbers(args)]
    if any(v < 0 or v > _WHOLE_LIMIT for v in values):
        raise FormulaError(NUM)
    return values


@function("GCD")
def gcd(*args: Value) -> float:
    return float(math.gcd(*_integers(args)))


@function("LCM")
def lcm(*args: Value) -> float:
    values = _integers(tuple(arg for arg in args if arg is not None))  # without those left out
    if 0 in values:
        return 0.0
    result = 1
    for value in values:
        # Stopping at the limit keeps the result small; a huge product takes quadratic time.
        result = math.lcm(result, value)
        if result > _WHOLE_LIMIT:
            raise FormulaError(NUM)
    return float(result)


def unary(
    name: str,
    operation: Callable[[float], float],
    domain: Callable[[float], bool] = lambda n: True,
    *,
    zero_is_div0: bool = False,
) -> None:
    def calculate(number: Scalar) -> float:
        n = to_number(number)
        if zero_is_div0 and n == 0:
            raise FormulaError(DIV0)
        if not domain(n):
            raise FormulaError(NUM)
        return operation(n)

    function(name, kind="scalar")(calculate)


def inside_angle(n: float) -> bool:
    return abs(n) < _ANGLE_LIMIT


unary("SIN", math.sin, inside_angle)
unary("COS", math.cos, inside_angle)
unary("TAN", math.tan, inside_angle)
unary("ASIN", math.asin, lambda n: -1 <= n <= 1)
unary("ACOS", math.acos, lambda n: -1 <= n <= 1)
unary("ATAN", math.atan)
unary("SINH", math.sinh, lambda n: abs(n) <= _SINH_LIMIT)
unary("COSH", math.cosh, lambda n: abs(n) <= _SINH_LIMIT)
unary("TANH", math.tanh)
unary("DEGREES", lambda n: flush(math.degrees(n)))
unary("RADIANS", lambda n: flush(math.radians(n)))


@function("ATAN2", kind="scalar")
def atan2(x: Scalar, y: Scalar) -> float:
    a, b = to_number(x), to_number(y)
    if a == 0 and b == 0:
        raise FormulaError(DIV0)
    return math.atan2(b, a)


@function("CEILING.MATH", kind="scalar", omitted={1: 1})
def ceiling_math(number: Scalar, significance: Scalar = 1, mode: Scalar = 0) -> float:
    n, s = to_number(number), abs(to_number(significance))
    if s == 0:
        return 0.0
    if n < 0 and to_number(mode) != 0:
        return -math.ceil(snap(-n / s)) * s
    return math.ceil(snap(n / s)) * s


@function("FLOOR.MATH", kind="scalar", omitted={1: 1})
def floor_math(number: Scalar, significance: Scalar = 1, mode: Scalar = 0) -> float:
    n, s = to_number(number), abs(to_number(significance))
    if s == 0:
        return 0.0
    if n < 0 and to_number(mode) != 0:
        return -math.floor(snap(-n / s)) * s
    return math.floor(snap(n / s)) * s


@function("SQRTPI", kind="scalar")
def sqrtpi(number: Scalar) -> float:
    n = to_number(number)
    if n < 0:
        raise FormulaError(NUM)
    return math.sqrt(n * math.pi)


def _paired_sum(first: Value, second: Value, combine: Callable[[float, float], float]) -> float:
    xs, ys = as_grid(first), as_grid(second)
    if xs.total_rows != ys.total_rows or xs.total_cols != ys.total_cols:
        raise FormulaError(NA)
    total = 0.0
    for x, y in zip(*aligned(xs, ys), strict=True):
        for item in (x, y):
            if isinstance(item, ExcelError):
                raise FormulaError(item)
        if is_number(x) and is_number(y):
            total += combine(x, y)
    return total


@function("SUMX2MY2", array=True, omitted={0: VALUE, 1: VALUE})
def sumx2my2(first: Value, second: Value) -> float:
    return _paired_sum(first, second, lambda x, y: x * x - y * y)


@function("SUMX2PY2", array=True, omitted={0: VALUE, 1: VALUE})
def sumx2py2(first: Value, second: Value) -> float:
    return _paired_sum(first, second, lambda x, y: x * x + y * y)


@function("SUMXMY2", array=True, omitted={0: VALUE, 1: VALUE})
def sumxmy2(first: Value, second: Value) -> float:
    return _paired_sum(first, second, lambda x, y: (x - y) ** 2)
