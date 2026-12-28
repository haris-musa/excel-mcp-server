"""Corrections to openpyxl's table of built-in number formats.

openpyxl lacks the section separators of format 44 (Accounting) and the colon of format 47, so
a cell with one of them would be read, shown and saved with a different format from Excel's.
"""

from openpyxl.styles.numbers import BUILTIN_FORMATS, BUILTIN_FORMATS_REVERSE

_CORRECT = {
    44: r'_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)',
    47: "mm:ss.0",
}


def install() -> None:
    """Correct the table of openpyxl. Safe to call again."""
    for number, code in _CORRECT.items():
        BUILTIN_FORMATS_REVERSE.pop(BUILTIN_FORMATS[number])
        BUILTIN_FORMATS[number] = code
        BUILTIN_FORMATS_REVERSE[code] = number
