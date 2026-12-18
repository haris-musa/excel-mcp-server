"""Pointing each PivotTable cache at its own records when the file is saved."""

from openpyxl import Workbook
from openpyxl.pivot.cache import CacheDefinition
from openpyxl.worksheet.worksheet import Worksheet


def prepare(workbook: Workbook) -> None:
    """Give each cache's records the number of the cache, and the link id it will get.

    openpyxl links a cache to its records before it gives them their number, so without this
    every cache after the first is linked to the first cache's records. It also finds caches
    by their content, and writing a cache sets its link id: a new cache shared by two
    PivotTables would change while written and be written twice, under two names.
    """
    caches: set[CacheDefinition] = set()
    for sheet in workbook.worksheets:
        if not isinstance(sheet, Worksheet):
            continue
        for pivot in sheet._pivots:  # pyright: ignore[reportAttributeAccessIssue]
            if pivot.cache not in caches:
                if pivot.cache.records is not None:
                    pivot.cache.id = "rId1"  # the only link of the cache's part
                    pivot.cache.records._id = len(caches) + 1
                caches.add(pivot.cache)
