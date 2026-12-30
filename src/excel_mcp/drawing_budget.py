"""Counting the charts and pictures of a workbook against its limit on cells.

openpyxl reads the part of a chart or picture again for every anchor that shows it, and keeps
what it read each time. So a small file that repeats one anchor could fill the memory. Each part
that is read for a drawing is counted, every time, before anything is made of it.
"""

from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from typing import Any
from zipfile import ZipFile

from openpyxl.reader import drawings, excel

from excel_mcp.cell_budget import CellBudget

# What takes the memory of one cell, as measured: elements of a chart, or bytes of a picture.
_ELEMENTS_PER_CELL = 4
_BYTES_PER_CELL = 512

_budget: ContextVar[CellBudget | None] = ContextVar("drawing_budget", default=None)
_find_images: Any = drawings.find_images


class _CountedArchive:
    """The part of a zip archive that openpyxl uses to read a drawing."""

    def __init__(self, archive: ZipFile, budget: CellBudget) -> None:
        self.namelist = archive.namelist
        self._archive = archive
        self._budget = budget

    def read(self, name: str) -> bytes:
        data = self._archive.read(name)
        # An element has one slash, in its end tag or before its ">", in any encoding.
        elements = data.count(b"/")
        self._budget.spend(1 + elements // _ELEMENTS_PER_CELL + len(data) // _BYTES_PER_CELL)
        self._budget.drawn.add(name)
        return data


@contextmanager
def counting_drawings(budget: CellBudget) -> Iterator[None]:
    """Spend the drawings of the workbooks loaded in the block from ``budget``."""
    budget.drawn = set()
    token = _budget.set(budget)
    try:
        yield
    finally:
        _budget.reset(token)


def _find_counted_images(archive: ZipFile, path: str) -> tuple[list[Any], list[Any]]:
    budget = _budget.get()
    return _find_images(archive if budget is None else _CountedArchive(archive, budget), path)


def install() -> None:
    """Replace the function of openpyxl. Safe to call again."""
    excel.find_images = _find_counted_images  # pyright: ignore[reportAttributeAccessIssue]
