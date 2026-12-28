"""Text that Excel reads as a number: when typed, when a CSV is opened, and in VALUE.

US English forms, as recorded from Excel: thousands separators, a percent sign before or
after the number, a leading dollar sign, parentheses for a negative number, an exponent, and
a whole number with a fraction such as ``1 1/2``. Dates are not read here.

With a decimal comma (European CSV files), an amount may also carry a euro sign before or after
it, as German or Dutch Excel reads it: ``1.698,53 €``, ``€ 1.234,5``; a no-break space
before the sign counts as a space.
"""

import re
import sys
from dataclasses import dataclass
from decimal import Decimal
from functools import cache

_SCIENTIFIC = "0.00E+00"
_CURRENCY = '"$"#,##0{0}_);[Red]("$"#,##0{0})'  # built-in formats 6 and 8
_EURO_AFTER = '#,##0{0} "€"'
_EURO_BEFORE = '"€" #,##0{0}'
_SPACE = r"[\s\u00a0]*"


@dataclass(frozen=True)
class NumberText:
    number: Decimal
    number_format: str | None  # the format Excel gives a General cell; None keeps General
    whole: bool  # written without a decimal point, exponent, percent sign or fraction


@cache
def _pattern(decimal: str) -> re.Pattern[str]:
    point = re.escape(decimal)
    group = re.escape("," if decimal == "." else ".")
    euro_before = rf"(?P<euro_before>€{_SPACE})?" if decimal == "," else ""
    euro_after = rf"(?P<euro_after>{_SPACE}€)?" if decimal == "," else ""
    return re.compile(
        rf"""(?P<open>\(\s*)?(?P<sign>[+-]\s*)?(?P<currency>\$\s*)?{euro_before}(?P<inner>\(\s*)?
        (?P<pre>%\s*)?(?P<lead>[+-]\s*)?
        (?:(?P<whole>\d{{1,3}}(?:{group}\d{{3}})+|\d+)
           (?:\ (?P<over>\d+)/(?P<under>\d+)|(?P<point>{point}\d*))?
         |(?P<fraction>{point}\d+))
        (?P<exponent>[eE][+-]?\d+)?
        (?P<post>\s*%)?{euro_after}(?P<inner_close>\s*\))?(?P<close>\s*\))?""",
        re.ASCII | re.VERBOSE,
    )


def read_number(text: str, decimal: str = ".") -> NumberText | None:
    """The number Excel reads in ``text`` (already stripped, ASCII digits), or None."""
    match = _pattern(decimal).fullmatch(text)
    if match is None or not _consistent(match):
        return None
    exponent = match["exponent"]
    if exponent and len(exponent.lstrip("eE+-").lstrip("0")) > 6:
        # Decimal itself overflows on an exponent this far out; Excel
        # keeps such a magnitude as text either way (see _in_range).
        return None
    has_point = match["point"] is not None or match["fraction"] is not None
    percent = bool(match["pre"] or match["post"])
    number = _magnitude(match, decimal)
    if percent:
        number = number.scaleb(-2)
    if match["open"] or match["inner"] or "-" in (match["sign"] or "") + (match["lead"] or ""):
        number = -number
    if not _in_range(number):
        return None
    if abs(number) < Decimal(sys.float_info.min):
        number = Decimal(0)
    whole = not (has_point or percent or match["exponent"] or match["under"])
    return NumberText(number + 0, _format(match, has_point), whole)


def _magnitude(match: re.Match[str], decimal: str) -> Decimal:
    group = "," if decimal == "." else "."
    whole = (match["whole"] or "").replace(group, "")
    if match["under"]:
        # Excel adds the fraction in floating point: 1 10/3 is 4.333333333333334.
        try:
            return Decimal(float(whole) + int(match["over"]) / int(match["under"]))
        except (OverflowError, ValueError):
            # Absurd digit counts overflow float and Python's int limit;
            # Decimal still reads them, and _in_range decides from there.
            return Decimal(whole or "0") + Decimal(match["over"]) / Decimal(match["under"])
    digits = whole + (match["point"] or match["fraction"] or "").replace(decimal, ".")
    return Decimal(digits + (match["exponent"] or ""))


def _in_range(number: Decimal) -> bool:
    """Excel keeps as text a magnitude from 1e308, and a zero written with a far exponent."""
    if number == 0:
        return -309 <= number.as_tuple().exponent <= 308  # pyright: ignore[reportOperatorIssue]
    return Decimal("1e-309") <= abs(number) < Decimal("1e308")


def _consistent(match: re.Match[str]) -> bool:
    opened = bool(match["open"]) + bool(match["inner"])
    closed = bool(match["inner_close"]) + bool(match["close"])
    signs = bool(match["sign"]) + bool(match["lead"])
    percent = match["pre"] or match["post"]
    if opened != closed or opened > 1 or opened + signs > 1:
        return False
    euro = match.groupdict().get("euro_before") or match.groupdict().get("euro_after")
    if (match["pre"] and match["post"]) or (percent and (match["currency"] or euro)):
        return False
    if euro and (match["currency"] or (match["euro_before"] and match["euro_after"])):
        return False
    if match["lead"] and not (match["currency"] or match["inner"] or match["pre"]):
        return False
    return not (match["under"] and (match["exponent"] or not match["under"].strip("0")))


def _format(match: re.Match[str], has_point: bool) -> str | None:
    places = ".00" if has_point or match["under"] else ""
    if match["exponent"]:
        return _SCIENTIFIC
    if match["pre"] or match["post"]:
        return f"0{places}%"
    if match["under"]:
        return "# ?/?" if len(match["under"].lstrip("0")) <= 1 else "# ??/??"
    if match["currency"]:
        return _CURRENCY.format(places)
    if match.groupdict().get("euro_after"):
        return _EURO_AFTER.format(places)
    if match.groupdict().get("euro_before"):
        return _EURO_BEFORE.format(places)
    if "," in (match["whole"] or "") or "." in (match["whole"] or ""):
        return f"#,##0{places}"
    return None


def number_value(reading: NumberText) -> int | float:
    """The value to store: an int for a whole number of up to 15 digits, else a float."""
    if reading.whole and abs(reading.number) < 10**15:
        return int(reading.number)
    return float(reading.number)
