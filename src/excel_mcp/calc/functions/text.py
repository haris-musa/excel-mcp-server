"""Text functions."""

import re
from itertools import cycle

from excel_mcp.calc.functions.helpers import flat
from excel_mcp.calc.functions.lookup import exact_extent
from excel_mcp.calc.numberformat import format_value
from excel_mcp.calc.registry import function
from excel_mcp.calc.textformat import format_fixed, format_number
from excel_mcp.calc.values import (
    MAX_TEXT,
    NA,
    VALUE,
    FormulaError,
    Grid,
    Scalar,
    UncalculableError,
    Value,
    parse_number,
    to_bool,
    to_int,
    to_number,
    to_text,
)
from excel_mcp.calc.wildcard import Wildcard
from excel_mcp.digits import ascii_digits


def _count(value: Scalar) -> int:
    count = to_int(value)
    if count < 0:
        raise FormulaError(VALUE)
    return count


@function("HYPERLINK", kind="scalar")
def hyperlink(link: Scalar, friendly_name: Scalar = ...) -> Scalar:  # pyright: ignore[reportArgumentType]
    return to_text(link) if friendly_name is ... else friendly_name


@function("LEN", kind="scalar")
def len_(text: Scalar) -> float:
    return float(len(to_text(text)))


@function("LEFT", kind="scalar")
def left(text: Scalar, count: Scalar = 1) -> str:
    return to_text(text)[: _count(count)]


@function("RIGHT", kind="scalar")
def right(text: Scalar, count: Scalar = 1) -> str:
    n = _count(count)
    return to_text(text)[-n:] if n else ""


@function("MID", kind="scalar")
def mid(text: Scalar, start: Scalar, count: Scalar) -> str:
    first = to_int(start)
    if first < 1:
        raise FormulaError(VALUE)
    return to_text(text)[first - 1 : first - 1 + _count(count)]


@function("UPPER", kind="scalar")
def upper(text: Scalar) -> str:
    return to_text(text).upper()


@function("LOWER", kind="scalar")
def lower(text: Scalar) -> str:
    return to_text(text).lower()


@function("PROPER", kind="scalar")
def proper(text: Scalar) -> str:
    return re.sub(r"[^\W\d_]+", lambda m: m.group().capitalize(), to_text(text))


@function("TRIM", kind="scalar")
def trim(text: Scalar) -> str:
    return re.sub(" +", " ", to_text(text).strip(" "))


@function("EXACT", kind="scalar")
def exact(first: Scalar, second: Scalar) -> bool:
    return to_text(first) == to_text(second)


@function("CONCAT")
def concat(*args: Value) -> str:
    return _joined("", [to_text(v) for v in flat(args)])


@function("CONCATENATE", kind="scalar")
def concatenate(*args: Scalar) -> str:
    return _limited("".join(to_text(v) for v in args))


@function("TEXTJOIN")
def textjoin(delimiter: Value, ignore_empty: Value, *args: Value) -> str:
    # Excel takes several delimiters in turn, starting again after the last one.
    separators = [to_text(v) for v in exact_extent(delimiter).flat()]
    skip = to_bool(ignore_empty)
    if not skip and any(isinstance(arg, Grid) and arg.clipped for arg in args):
        raise UncalculableError("TEXTJOIN with the empty values of whole rows or columns")
    items = [i for i in (to_text(v) for v in flat(args)) if i or not skip]
    pieces = [piece for pair in zip(items, cycle(separators), strict=False) for piece in pair]
    return _joined("", pieces[:-1])


def joined_length(separator: str, items: list[str]) -> int:
    return sum(map(len, items)) + len(separator) * max(len(items) - 1, 0)


def _joined(separator: str, items: list[str]) -> str:
    """The items joined, refused before a result longer than a cell is built."""
    if joined_length(separator, items) > MAX_TEXT:
        raise FormulaError(VALUE)
    return separator.join(items)


def _limited(text: str) -> str:
    if len(text) > MAX_TEXT:
        raise FormulaError(VALUE)
    return text


@function("SUBSTITUTE", kind="scalar")
def substitute(text: Scalar, old: Scalar, new: Scalar, instance: Scalar = ...) -> str:  # pyright: ignore[reportArgumentType]
    source, target, replacement = to_text(text), to_text(old), to_text(new)
    if not target:
        return source
    if instance is ...:
        grown = source.count(target) * (len(replacement) - len(target))
        if len(source) + grown > MAX_TEXT:
            raise FormulaError(VALUE)
        return source.replace(target, replacement)
    which = to_int(instance)
    if which < 1:
        raise FormulaError(VALUE)
    position = -1
    for _ in range(which):
        position = source.find(target, position + 1)
        if position < 0:
            return source
    if len(source) + len(replacement) - len(target) > MAX_TEXT:
        raise FormulaError(VALUE)
    return source[:position] + replacement + source[position + len(target) :]


def _start(within: str, start: Scalar) -> int:
    first = to_int(start)
    if first < 1 or first > len(within) + (0 if within else 1):
        raise FormulaError(VALUE)
    return first - 1


@function("FIND", kind="scalar")
def find(needle: Scalar, text: Scalar, start: Scalar = 1) -> float:
    within = to_text(text)
    index = within.find(to_text(needle), _start(within, start))
    if index < 0:
        raise FormulaError(VALUE)
    return float(index + 1)


@function("SEARCH", kind="scalar")
def search(needle: Scalar, text: Scalar, start: Scalar = 1) -> float:
    within = to_text(text)
    pattern = to_text(needle)
    begin = _start(within, start)
    index = Wildcard(pattern).search(within, begin)
    if index is None:
        raise FormulaError(VALUE)
    return float(index + 1)


@function("REPT", kind="scalar")
def rept(text: Scalar, count: Scalar) -> str:
    source, times = to_text(text), _count(count)
    if len(source) * times > MAX_TEXT:
        raise FormulaError(VALUE)
    return source * times


@function("VALUE", kind="scalar")
def value(text: Scalar) -> float:
    if isinstance(text, bool):
        raise FormulaError(VALUE)
    if isinstance(text, str):
        number = parse_number(text)
        if number is None:
            raise FormulaError(VALUE)
        return number
    return to_number(text)


@function("NUMBERVALUE", kind="scalar")
def numbervalue(text: Scalar, decimal: Scalar = ".", group: Scalar = ",") -> float:
    # Excel drops spaces, tabs and line breaks, but no other white space such as U+00A0.
    body = re.sub(r"[ \t\n\r]", "", ascii_digits(to_text(text)))
    decimal_text, group_text = to_text(decimal), to_text(group)
    if not decimal_text or not group_text:
        raise FormulaError(VALUE)
    # Excel uses only the first character of a longer separator.
    decimal_mark, group_mark = decimal_text[0], group_text[0]
    if decimal_mark == group_mark:
        raise FormulaError(VALUE)
    stripped = body.rstrip("%")
    percents = len(body) - len(stripped)
    whole, point, fraction = stripped.partition(decimal_mark)
    if decimal_mark in fraction or group_mark in fraction:
        raise FormulaError(VALUE)
    cleaned = whole.replace(group_mark, "") + ("." + fraction if point else "")
    if not cleaned:
        return 0.0
    # With the separators made Excel's own, the rest reads as VALUE reads it: currency,
    # parentheses, a leading percent sign, times, and dates.
    number = parse_number(cleaned)
    if number is None:
        raise FormulaError(VALUE)
    return number / 100**percents


_FRACTION = re.compile(r"[0#?]\s*/\s*[0-9#?]")
_FRACTION_UNITS = 64  # a fraction format searches the denominators for the closest one


def _format_steps(number: Scalar, fmt: Scalar) -> int:
    return _FRACTION_UNITS if isinstance(fmt, str) and _FRACTION.search(fmt) else 1


@function("TEXT", kind="scalar", cost=_format_steps)
def text_(number: Scalar, fmt: Scalar) -> str:
    if to_text(fmt) == "":
        return to_text(number) if isinstance(number, bool | str) else ""
    if isinstance(number, bool):
        return format_value(to_text(number), to_text(fmt))
    if isinstance(number, str):
        parsed = parse_number(number)
        if parsed is None:
            return format_value(number, to_text(fmt))
        number = parsed
    return format_number(to_number(number), to_text(fmt))


@function("DOLLAR", kind="scalar")
def dollar(number: Scalar, decimals: Scalar = 2) -> str:
    n = to_number(number)
    shown = format_fixed(abs(n), to_int(decimals), grouping=True)
    return f"(${shown})" if n < 0 else f"${shown}"


@function("FIXED", kind="scalar", omitted={1: 2})
def fixed(number: Scalar, decimals: Scalar = 2, no_commas: Scalar = False) -> str:
    return format_fixed(to_number(number), to_int(decimals), grouping=not to_bool(no_commas))


@function("CHAR", kind="scalar")
def char(number: Scalar) -> str:
    code = to_int(number)
    if not 1 <= code <= 255:
        raise FormulaError(VALUE)
    # Excel gives the control character for the five codes Windows-1252 leaves undefined.
    if code in {129, 141, 143, 144, 157}:
        return chr(code)
    return bytes([code]).decode("cp1252")


@function("CODE", kind="scalar")
def code(text: Scalar) -> float:
    first = to_text(text)[:1]
    if not first:
        raise FormulaError(VALUE)
    if 0x80 <= ord(first) <= 0x9F:
        return float(ord(first))
    return float(first.encode("cp1252", errors="replace")[0])


@function("UNICHAR", kind="scalar")
def unichar(number: Scalar) -> str:
    code = to_int(number)
    if not 1 <= code <= 0x10FFFF:
        raise FormulaError(VALUE)
    surrogate = 0xD800 <= code <= 0xDFFF
    noncharacter = 0xFDD0 <= code <= 0xFDEF or code & 0xFFFE == 0xFFFE
    if surrogate or noncharacter:
        raise FormulaError(NA)
    return chr(code)


@function("UNICODE", kind="scalar")
def unicode_(text: Scalar) -> float:
    first = to_text(text)[:1]
    if not first:
        raise FormulaError(VALUE)
    return float(ord(first))


@function("REPLACE", kind="scalar")
def replace(text: Scalar, start: Scalar, count: Scalar, new: Scalar) -> str:
    source, first = to_text(text), to_int(start)
    if first < 1 or to_int(count) < 0:
        raise FormulaError(VALUE)
    return _limited(source[: first - 1] + to_text(new) + source[first - 1 + to_int(count) :])


@function("CLEAN", kind="scalar")
def clean(text: Scalar) -> str:
    return "".join(c for c in to_text(text) if ord(c) >= 32)


@function("ENCODEURL", kind="scalar")
def encodeurl(text: Scalar) -> str:
    """Percent-encode the UTF-8 bytes of the text, keeping letters, digits and "-_." only."""
    safe = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_."
    return _limited(
        "".join(c if c in safe else "".join(f"%{b:02X}" for b in c.encode()) for c in to_text(text))
    )
