"""Size and position of note boxes across edits to a sheet."""

from bisect import bisect_right
from itertools import accumulate

from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.package.anchors import EMU_PER_PIXEL, EMU_PER_POINT, Geometry
from excel_mcp.package.note_xml import Place
from excel_mcp.refs import MAX_COLUMN, MAX_ROW


class _Axis:
    """Distances along rows or columns, indexed only where their sizes differ from default."""

    def __init__(self, maximum: int, default: int, sizes: dict[int, int]) -> None:
        self.maximum = maximum
        self.default = default
        self.lines = sorted(sizes)
        self.extra = list(accumulate((sizes[i] - default for i in self.lines), initial=0))

    def start(self, line: int) -> int:
        """Distance to the start of a zero-based line, in EMU."""
        return line * self.default + self.extra[bisect_right(self.lines, line)]

    def length(self, first: int, offset: int, last: int, end: int) -> int:
        stop = min(self.start(last) + end * EMU_PER_PIXEL, self.start(last + 1))
        return stop - self.start(first) - offset * EMU_PER_PIXEL

    def _point(self, distance: int) -> tuple[int, int]:
        line = bisect_right(range(self.maximum), distance, key=self.start) - 1
        return line, round((distance - self.start(line)) / EMU_PER_PIXEL)

    def fit(self, first: int, offset: int, length: int) -> tuple[int, int, int, int]:
        """Shift the first corner inward if the last would fall beyond the sheet."""
        limit = self.start(self.maximum)
        start = self.start(max(first, 0)) + offset * EMU_PER_PIXEL
        start = max(0, min(start, limit - length))
        return *self._point(start), *self._point(min(limit, start + max(0, length)))


class Grid:
    def __init__(self, sheet: Worksheet) -> None:
        for dimension in sheet.column_dimensions.values():
            dimension.reindex()
        geometry = Geometry(sheet)
        # Lazy sheets already hold every dimension. Iterating the wrapper loads their cells.
        heights = {
            i: 0 if dim.hidden else round(dim.height * EMU_PER_POINT)
            for i, dim in dict.items(sheet.row_dimensions)
            if dim.hidden or dim.height
        }
        self.rows = _Axis(MAX_ROW, geometry.default_row, heights)
        self.columns = _Axis(MAX_COLUMN, geometry.default_column, geometry.columns)

    def size(self, anchor: tuple[int, ...]) -> tuple[int, int]:
        left, x, top, y, right, x2, bottom, y2 = anchor
        return self.columns.length(left, x, right, x2), self.rows.length(top, y, bottom, y2)

    def moved(
        self, anchor: tuple[int, ...], size: tuple[int, int], old: Place, new: Place
    ) -> bytes:
        left, x, top, y, *_ = anchor
        left, x, right, x2 = self.columns.fit(left + new[1] - old[1], x, size[0])
        top, y, bottom, y2 = self.rows.fit(top + new[0] - old[0], y, size[1])
        return f"{left}, {x}, {top}, {y}, {right}, {x2}, {bottom}, {y2}".encode()
