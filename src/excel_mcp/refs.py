"""Parsing and formatting of A1-style cell references."""

import re
from collections.abc import Callable
from dataclasses import dataclass, replace

from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.worksheet.cell_range import CellRange as SheetRange

from excel_mcp.digits import ascii_digits
from excel_mcp.errors import InvalidArgumentError, LimitExceededError

MAX_ROW = 1_048_576
MAX_COLUMN = 16_384

# A column and a row that exist, as regular expressions: ZIP1 and A1048577 are names.
COLUMN = r"(?:[A-Za-z]{1,2}|[A-Wa-w][A-Za-z]{2}|[Xx](?:[A-Ea-e][A-Za-z]|[Ff][A-Da-d]))"
ROW = (
    r"(?:0*(?:[1-9][0-9]{0,5}|10[0-3][0-9]{4}|104[0-7][0-9]{3}|1048[0-4][0-9]{2}"
    r"|10485[0-6][0-9]|104857[0-6]))"
)

_COLUMN_SPAN = re.compile(r"([A-Za-z]{1,3}):([A-Za-z]{1,3})")
_ROW_SPAN = re.compile(r"(\d+):(\d+)", re.ASCII)


@dataclass(frozen=True)
class CellRange:
    """A rectangular block of cells, 1-based and inclusive."""

    min_row: int
    min_col: int
    max_row: int
    max_col: int

    @property
    def rows(self) -> int:
        return self.max_row - self.min_row + 1

    @property
    def cols(self) -> int:
        return self.max_col - self.min_col + 1

    @property
    def size(self) -> int:
        return self.rows * self.cols

    @property
    def top_left(self) -> str:
        return cell_name(self.min_row, self.min_col)

    @classmethod
    def of(cls, area: SheetRange) -> "CellRange":
        return cls(area.min_row, area.min_col, area.max_row, area.max_col)

    def overlaps(self, other: "CellRange") -> bool:
        return not (
            self.max_row < other.min_row
            or other.max_row < self.min_row
            or self.max_col < other.min_col
            or other.max_col < self.min_col
        )

    def contains(self, row: int, col: int) -> bool:
        return self.min_row <= row <= self.max_row and self.min_col <= col <= self.max_col

    def shared(self, other: "CellRange") -> tuple[range, range]:
        """The rows and the columns both ranges have."""
        return (
            range(max(self.min_row, other.min_row), min(self.max_row, other.max_row) + 1),
            range(max(self.min_col, other.min_col), min(self.max_col, other.max_col) + 1),
        )

    def minus(self, hole: "CellRange") -> list["CellRange"]:
        """The parts of this range outside ``hole``, as the bands above, below, left and right."""
        if not self.overlaps(hole):
            return [self]
        top, bottom = max(self.min_row, hole.min_row), min(self.max_row, hole.max_row)
        parts = [
            replace(self, max_row=hole.min_row - 1),
            replace(self, min_row=hole.max_row + 1),
            replace(self, min_row=top, max_row=bottom, max_col=hole.min_col - 1),
            replace(self, min_row=top, max_row=bottom, min_col=hole.max_col + 1),
        ]
        return [p for p in parts if p.min_row <= p.max_row and p.min_col <= p.max_col]

    def within(self, max_cells: int) -> "CellRange":
        """Return the range, or raise if it has more than ``max_cells`` cells."""
        if self.size > max_cells:
            raise LimitExceededError(
                f"Range {self} has {self.size:,} cells; at most {max_cells:,} can be "
                "processed per call. Use a smaller range, or raise --max-cells."
            )
        return self

    def __str__(self) -> str:
        start = self.top_left
        end = cell_name(self.max_row, self.max_col)
        return start if start == end else f"{start}:{end}"


def clip_areas(areas: list[CellRange], hole: CellRange) -> tuple[list[CellRange], int, int] | None:
    """The areas without ``hole``, and how far their top-left corner moved down and right;
    None when nothing is left. A rule's relative formulas follow its corner."""
    kept = [part for area in areas for part in area.minus(hole)]
    if not kept:
        return None
    rows = min(a.min_row for a in kept) - min(a.min_row for a in areas)
    cols = min(a.min_col for a in kept) - min(a.min_col for a in areas)
    return kept, rows, cols


def cell_name(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def parse_range(ref: str) -> CellRange:
    """Parse a bounded range such as ``B2`` or ``A1:C10`` (``$`` markers allowed)."""
    text = ascii_digits(ref.strip())
    invalid = InvalidArgumentError(
        f"Invalid range {ref!r}. Use A1 notation such as 'B2' or 'A1:C10'."
    )
    if not text.isascii():  # openpyxl reads any Unicode digit, Excel only the ones folded here
        raise invalid
    try:
        min_col, min_row, max_col, max_row = range_boundaries(text)
    except (ValueError, TypeError):
        raise invalid from None
    if min_col is None or min_row is None or max_col is None or max_row is None:
        raise InvalidArgumentError(
            f"Range {ref!r} must have explicit rows and columns, such as 'A1:C10'."
        )
    cell_range = CellRange(
        min_row=min(min_row, max_row),
        min_col=min(min_col, max_col),
        max_row=max(min_row, max_row),
        max_col=max(min_col, max_col),
    )
    _check_rows(cell_range.min_row, cell_range.max_row)
    if cell_range.max_col > MAX_COLUMN:
        raise InvalidArgumentError(
            f"Column {get_column_letter(cell_range.max_col)} is past "
            f"{get_column_letter(MAX_COLUMN)}, the last column."
        )
    return cell_range


def parse_clamped_range(ref: str, used: Callable[[], CellRange]) -> CellRange:
    """`parse_range`, also accepting whole columns ('B:D') or rows ('2:3') limited to the
    used range, which is only looked up for those."""
    text = ascii_digits(ref.strip().replace("$", ""))
    column_span = _COLUMN_SPAN.fullmatch(text)
    if column_span:
        first, last = sorted(_column_number(letters) for letters in column_span.groups())
        area = used()
        return CellRange(area.min_row, first, area.max_row, last)
    row_span = _ROW_SPAN.fullmatch(text)
    if row_span:
        first, last = sorted(row_number(number) for number in row_span.groups())
        _check_rows(first, last)
        area = used()
        return CellRange(first, area.min_col, last, area.max_col)
    return parse_range(ref)


def row_number(digits: str) -> int:
    """The row ``digits`` stand for; for more digits than a row has (int() refuses thousands of
    them), one past the last row."""
    digits = digits.lstrip("0") or "0"
    return int(digits) if len(digits) <= len(str(MAX_ROW)) else MAX_ROW + 1


def _check_rows(first: int, last: int) -> None:
    if first < 1:
        raise InvalidArgumentError("Row 0 is not valid; rows start at 1.")
    if last > MAX_ROW:
        raise InvalidArgumentError(f"Row {last} is past {MAX_ROW}, the last row.")


def _column_number(letters: str) -> int:
    number = column_index_from_string(letters.upper())
    if number > MAX_COLUMN:
        raise InvalidArgumentError(
            f"Column {letters.upper()} is past {get_column_letter(MAX_COLUMN)}, the last column."
        )
    return number


def parse_cell(ref: str) -> tuple[int, int]:
    """Parse a single cell such as ``B2`` into ``(row, column)``."""
    cell_range = parse_range(ref)
    if cell_range.size != 1:
        raise InvalidArgumentError(f"Expected a single cell such as 'B2', got {ref!r}.")
    return cell_range.min_row, cell_range.min_col
