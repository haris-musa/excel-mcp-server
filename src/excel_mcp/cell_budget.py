"""A limit on the cells that a workbook's sheets make openpyxl create.

Memory use is set by the number of cells created, not by the size of the file: a sheet of
millions of empty cells is a few hundred kilobytes. So every sheet is counted before it is
parsed, and what is created cannot pass the limit. Rows count as cells (openpyxl keeps their
attributes), and so does every cell of a merged range or hyperlink range, which it creates
from the one element that names the range.
"""

from collections import Counter
from pathlib import Path
from typing import IO
from xml.parsers import expat

from openpyxl.reader.excel import ExcelReader
from openpyxl.xml.constants import SHEET_MAIN_NS, WORKSHEET_TYPE

from excel_mcp.errors import LimitExceededError
from excel_mcp.refs import parse_range
from excel_mcp.text_budget import TextBudget

_CHUNK = 1 << 20
_NAMESPACE = f"{SHEET_MAIN_NS} "
_COUNTED = {f"{_NAMESPACE}c", f"{_NAMESPACE}row"}
_FORMULA = f"{_NAMESPACE}f"
_MERGED = f"{_NAMESPACE}mergeCell"
_LINKED = f"{_NAMESPACE}hyperlink"
# A cell that holds a link takes about three times the memory of one that does not.
_LINK_COST = 3
# Formula text that shared formulas expand to, per cell. Real sheets use a tenth of it; a
# filled-down column of 300-character formulas on 200,000 rows, six columns wide, fits. The
# text is kept in memory and saved again, about ten bytes of memory for each character.
_FORMULA_CHARS_PER_CELL = 128


class CellBudget:
    """The cells that may still be created for one workbook, shared by all its sheets, and the
    formula text that its shared formulas may still expand to."""

    def __init__(self, limit: int) -> None:
        self.limit = limit
        self.used = 0
        self.drawn: set[str] = set()  # the parts counted for the drawings of the last workbook
        self.formula_text = TextBudget(
            limit,
            "The shared formulas of the workbook would expand to more than {limit} characters "
            "of formula text, which takes too long to load. Split it into smaller workbooks, "
            "or raise --max-loaded-cells.",
            _FORMULA_CHARS_PER_CELL,
        )

    def spend(self, count: int) -> None:
        self.used += count
        if self.used > self.limit:
            raise LimitExceededError(
                f"The workbook has more than {self.limit:,} cells and rows to load, with its "
                "charts and pictures counted as cells, which would use too much memory. Read it "
                "with read_range, split it into smaller workbooks, or raise --max-loaded-cells."
            )


def spend_sheet(
    source: IO[bytes], budget: CellBudget, *, cells: bool = True, formulas: bool = True
) -> None:
    """Spend what loading one worksheet's XML creates, before any of it is loaded: its cells
    and rows, stopping at the first one over the limit, and the text of its shared formulas.

    A shared formula is stored once, as its master, and each other cell of the group names
    only the group (`si`). Loading translates the master's text for every one of those cells.
    """
    parser = expat.ParserCreate(namespace_separator=" ")
    users: Counter[str] = Counter()
    masters: dict[str, int] = {}

    def start(name: str, attributes: dict[str, str]) -> None:
        if name == _FORMULA:
            if formulas and attributes.get("t") == "shared":
                share(attributes.get("si", ""))
        elif not cells:
            return
        elif name in _COUNTED:
            budget.spend(1)
        elif name == _MERGED:
            budget.spend(parse_range(attributes["ref"]).size)
        elif name == _LINKED:
            budget.spend(_LINK_COST * parse_range(attributes["ref"]).size)

    def share(group: str) -> None:
        users[group] += 1
        length = 0

        def text(part: str) -> None:
            nonlocal length
            length += len(part)

        def end(name: str) -> None:
            if name == _FORMULA:
                # The longest, should several cells give a text for the group.
                masters[group] = max(masters.get(group, 0), length)
                parser.CharacterDataHandler = parser.EndElementHandler = None

        parser.CharacterDataHandler = text
        parser.EndElementHandler = end

    parser.StartElementHandler = start
    while chunk := source.read(_CHUNK):
        parser.Parse(chunk, False)
    parser.Parse(b"", True)
    budget.formula_text.spend(sum(masters[group] * count for group, count in users.items()))


def check_workbook(path: Path, budget: CellBudget, *, cells: bool = True) -> None:
    """Spend what loading all of a workbook's worksheets would create. Streaming creates no
    cells, only the text of formulas: ``cells=False``."""
    reader = ExcelReader(path)
    try:
        reader.read_manifest()
        for part in reader.package.findall(WORKSHEET_TYPE):
            with reader.archive.open(part.PartName.lstrip("/")) as source:
                spend_sheet(source, budget, cells=cells)
    finally:
        reader.archive.close()
