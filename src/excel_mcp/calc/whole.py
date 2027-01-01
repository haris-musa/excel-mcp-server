"""Arrays calculated from whole columns or rows, such as ``A:A=""``.

Only the used part of a whole column is read, and every cell after it is blank. An array made
from it holds the results for the used part, and once more the result for a blank line: the
result of each of the million lines that follow.
"""

from excel_mcp.calc.values import Grid, Scalar, UncalculableError, Value, is_number

# Functions that read nothing but the numbers and errors of an array, so lines without a number
# make no difference to them however many there are.
_NUMBERS_ONLY = frozenset({
    "AGGREGATE", "AVEDEV", "CORREL", "COVARIANCE.P", "COVARIANCE.S", "DEVSQ", "GEOMEAN", "HARMEAN",
    "INTERCEPT", "KURT", "MEDIAN", "MODE", "MODE.MULT", "MODE.SNGL", "PEARSON", "PERCENTILE",
    "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK", "PERCENTRANK.EXC", "PERCENTRANK.INC",
    "PRODUCT", "QUARTILE", "QUARTILE.EXC", "QUARTILE.INC", "RSQ", "SKEW", "SKEW.P", "SLOPE",
    "STDEV", "STDEV.P", "STDEV.S", "STDEVP", "STEYX", "SUMSQ", "SUMX2MY2", "SUMX2PY2", "SUMXMY2",
    "TRIMMEAN", "VAR", "VAR.P", "VAR.S", "VARP",
})  # fmt: skip
# Functions whose result is the same whether a line occurs once or a million times.
_ONCE_IS_ENOUGH = frozenset({"AND", "MAX", "MIN", "OR"})
# Functions that join text, to which empty text adds nothing.
_TEXT_ONLY = frozenset({"CONCAT", "TEXTJOIN"})
# Functions that take the lines that are not held into account themselves.
_COUNTS_LINES = frozenset({
    "AVERAGE", "COLUMNS", "COUNT", "COUNTA", "HLOOKUP", "INDEX", "LARGE", "LOOKUP", "MATCH",
    "ROWS", "SMALL", "SUM", "SUMPRODUCT", "VLOOKUP", "XLOOKUP", "XMATCH",
})  # fmt: skip


class WholeArray(Grid):
    """An array of whole columns (or rows), in which each line after those held is ``edge``."""

    def __init__(self, rows: list[list[Value]], edge: list[Scalar], *, columns: bool) -> None:
        super().__init__(rows)
        self.edge = edge
        self.clipped_rows = columns
        self.clipped_cols = not columns

    @property
    def unheld(self) -> int:
        """How many lines there are after those held."""
        if self.clipped_rows:
            return self.total_rows - self.height
        return self.total_cols - self.width

    def beyond(self, row: int, col: int) -> Scalar:
        return self.edge[col if self.clipped_rows else row]

    def with_edge(self) -> "WholeArray":
        """The same array with one more of its lines held."""
        if self.clipped_rows:
            rows = [*self.rows, list(self.edge)]
        else:
            rows = [[*row, last] for row, last in zip(self.rows, self.edge, strict=True)]
        return WholeArray(rows, self.edge, columns=self.clipped_rows)


def without_blanks(grid: Grid) -> Grid:
    """The values a formula leaves in cells, where a blank one is 0."""
    rows = [[0 if item is None else item for item in line] for line in grid.rows]
    if isinstance(grid, WholeArray):
        edge: list[Scalar] = [0 if item is None else item for item in grid.edge]
        return WholeArray(rows, edge, columns=grid.clipped_rows)
    if grid.clipped_rows or grid.clipped_cols:
        lines = grid.width if grid.clipped_rows else grid.height
        return WholeArray(rows, [0] * lines, columns=grid.clipped_rows)
    return Grid(rows)


def readable(name: str, value: Value) -> Value:
    """An argument as the function can read it: a whole array with a line of those not held.

    Refused where the number of those lines would change the result.
    """
    if not isinstance(value, WholeArray) or name in _COUNTS_LINES:
        return value
    if (
        name in _ONCE_IS_ENOUGH
        or (name in _NUMBERS_ONLY and not any(is_number(v) for v in value.edge))
        or (name in _TEXT_ONLY and all(v is None or v == "" for v in value.edge))
    ):
        return value.with_edge()
    raise UncalculableError(f"{name} of an array of whole rows or columns")
