"""A table loaded from Power Query keeps a query table part that matches its columns.

The fixture was saved by Microsoft Excel; see tests/fixtures/README.md. Each expected part
is what Excel itself writes for the same edit.
"""

import io
import re
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest
from openpyxl import load_workbook
from openpyxl.chart import BarChart
from openpyxl.workbook.defined_name import DefinedName

from excel_mcp.package import capture, query_tables, restore
from excel_mcp.package.model import Part
from tests.conftest import ToolCall
from tests.package_support import (
    assert_package_is_consistent,
    copy_fixture,
    read_parts,
    relationships,
    sheet_part,
    text,
)

pytestmark = pytest.mark.anyio

BOOK = {"path": "book.xlsx", "sheet": "Stock"}
QUERY_TABLE = "xl/queryTables/queryTable1.xml"
TABLE = "xl/tables/table1.xml"


async def _edited(call: ToolCall, files: Path, tool: str, **arguments: object) -> dict[str, str]:
    copy_fixture(files, "excel_query_table.xlsx")
    await call(tool, **BOOK, **arguments)
    parts = read_parts(files / "book.xlsx")
    assert_package_is_consistent(parts)
    load_workbook(files / "book.xlsx").close()
    names = re.findall(r"<definedName\b[^>]*>([^<]*)<", text(parts, "xl/workbook.xml"))
    return {
        "fields": _fields(text(parts, QUERY_TABLE)),
        "refresh": re.findall(r"<queryTableRefresh\b[^>]*>", text(parts, QUERY_TABLE))[0],
        "deleted": " ".join(re.findall(r'<deletedField name="([^"]*)"', text(parts, QUERY_TABLE))),
        "columns": _columns(text(parts, TABLE)),
        "name": " ".join(names),
    }


def _fields(xml: str) -> str:
    fields = re.findall(r"<queryTableField\b([^>]*?)/?>", xml)
    return " | ".join(" ".join(f.split()) for f in fields)


def _columns(xml: str) -> str:
    columns = re.findall(r"<tableColumn\b([^>]*?)/?>", xml)
    return " | ".join(
        " ".join(sorted(re.findall(r'(?:id|uniqueName|queryTableFieldId)="[^"]*"', c)))
        for c in columns
    )


async def test_the_query_table_part_survives_an_edit(call: ToolCall, files: Path) -> None:
    copy_fixture(files, "excel_query_table.xlsx")
    await call("write_range", **BOOK, at="D1", rows=[["note"]])
    parts = read_parts(files / "book.xlsx")

    links = relationships(parts, TABLE)
    assert ("queryTable", QUERY_TABLE) in links.values()
    assert TABLE in [t for _, t in relationships(parts, sheet_part(parts, "Stock")).values()]
    assert 'tableType="queryTable"' in text(parts, TABLE)
    assert_package_is_consistent(parts)


async def test_an_inserted_column_gets_an_unbound_field(call: ToolCall, files: Path) -> None:
    found = await _edited(call, files, "insert_rows_or_columns", axis="columns", start=2, count=1)

    assert found["fields"] == (
        'id="1" name="Name" tableColumnId="3" | id="3" dataBound="0" tableColumnId="5"'
        ' | id="2" name="Qty" tableColumnId="4"'
    )
    assert found["columns"] == (
        'id="3" queryTableFieldId="1" uniqueName="3"'
        ' | id="5" queryTableFieldId="3" uniqueName="5"'
        ' | id="4" queryTableFieldId="2" uniqueName="4"'
    )
    assert 'nextId="4"' in found["refresh"]
    assert "unboundColumns" not in found["refresh"]
    assert found["name"] == "Stock!$A$1:$C$4"


async def test_a_deleted_column_is_listed_as_a_deleted_field(call: ToolCall, files: Path) -> None:
    found = await _edited(call, files, "delete_rows_or_columns", axis="columns", start=2, count=1)

    assert found["fields"] == 'id="1" name="Name" tableColumnId="3"'
    assert found["deleted"] == "Qty"
    assert found["name"] == "Stock!$A$1:$A$4"


async def test_columns_added_by_resizing_are_unbound_at_the_right(
    call: ToolCall, files: Path
) -> None:
    found = await _edited(call, files, "set_table", name="Stock", range="A1:D4")

    assert found["fields"].endswith(
        'id="3" dataBound="0" tableColumnId="5" | id="4" dataBound="0" tableColumnId="6"'
    )
    assert 'unboundColumnsRight="2"' in found["refresh"]
    assert found["name"] == "Stock!$A$1:$B$4"


async def test_the_name_shrinks_with_the_table(call: ToolCall, files: Path) -> None:
    found = await _edited(call, files, "set_table", name="Stock", range="A1:A4")

    assert found["deleted"] == "Qty"
    assert found["name"] == "Stock!$A$1:$A$4"


async def test_a_copied_query_table_is_a_plain_table(call: ToolCall, files: Path) -> None:
    copy_fixture(files, "excel_query_table.xlsx")
    await call("copy_sheet", path="book.xlsx", sheet="Stock", new_name="Copy")
    parts = read_parts(files / "book.xlsx")
    tables = {
        t
        for _, t in relationships(parts, sheet_part(parts, "Copy")).values()
        if t.startswith("xl/tables/")
    }

    assert len(tables) == 1
    copy = text(parts, tables.pop())
    assert "queryTable" not in copy
    assert ("queryTable", QUERY_TABLE) in relationships(parts, TABLE).values()
    assert_package_is_consistent(parts)


async def test_query_table_defined_name_survives_preceding_chartsheet(
    call: ToolCall, files: Path
) -> None:
    """When a Chartsheet precedes the query-table worksheet, localSheetId stays valid and the
    hidden definedName updates its range on resize instead of corrupting the workbook."""
    book_path = copy_fixture(files, "excel_query_table.xlsx")

    # Add a real Chartsheet at tab index 0 (shifting Data -> 1, Stock -> 2) using package
    # capture/restore so the fixture's query table part is preserved intact.
    workbook = load_workbook(book_path)
    capture(book_path, workbook, 10_000_000)
    workbook["Data"].defined_names["DataLocal"] = DefinedName("DataLocal", attr_text="Data!$A$1")
    chart_sheet = workbook.create_chartsheet("Chart1", index=0)
    chart_sheet.add_chart(BarChart())
    buffer = io.BytesIO()
    workbook.save(buffer)
    book_path.write_bytes(restore.apply(workbook, buffer.getvalue()))

    # Confirm the setup workbook opens cleanly with Chart1 at 0, Data at 1, Stock at 2.
    reloaded = load_workbook(book_path)
    assert reloaded.sheetnames == ["Chart1", "Data", "Stock"]
    assert "DataLocal" in reloaded["Data"].defined_names
    reloaded.close()

    await call("set_table", **BOOK, name="Stock", range="A1:A4")
    saved = read_parts(book_path)
    saved_wb = text(saved, "xl/workbook.xml")
    assert re.search(
        r'<definedName\b[^>]*name="ExternalData_1"[^>]*localSheetId="2"[^>]*>Stock!\$A\$1:\$A\$4</definedName>',
        saved_wb,
    ) or re.search(
        r'<definedName\b[^>]*localSheetId="2"[^>]*name="ExternalData_1"[^>]*>Stock!\$A\$1:\$A\$4</definedName>',
        saved_wb,
    )
    assert_package_is_consistent(saved)

    # Workbook still opens cleanly via both openpyxl and describe_workbook.
    after = load_workbook(book_path)
    assert after.sheetnames == ["Chart1", "Data", "Stock"]
    assert "DataLocal" in after["Data"].defined_names
    assert "ExternalData_1" in after["Stock"].defined_names
    after.close()
    info = await call("describe_workbook", path="book.xlsx")
    assert any(s["name"] == "Stock" for s in info["sheets"])


def test_reconcile_preserves_xml_namespace_prefix_on_rewritten_fields() -> None:
    """Prefixed SpreadsheetML query tables preserve their prefix on added and deleted fields."""
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    qt_xml = (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<x:queryTable xmlns:x="{ns}" name="ExternalData_1" connectionId="1">'
        f'<x:queryTableRefresh nextId="3">'
        f'<x:queryTableFields count="2">'
        f'<x:queryTableField id="1" name="Item" tableColumnId="1"/>'
        f'<x:queryTableField id="2" name="Qty" tableColumnId="2"/>'
        f"</x:queryTableFields>"
        f"</x:queryTableRefresh>"
        f"</x:queryTable>"
    ).encode()
    # Keep column 1 (Item), drop column 2 (Qty), and add a new unbound column 3 (Extra).
    table_xml = (
        f'<table xmlns="{ns}" id="1" name="Stock" displayName="Stock" ref="A1:B4">'
        f'<tableColumns count="2">'
        f'<tableColumn id="1" uniqueName="1" name="Item" queryTableFieldId="1"/>'
        f'<tableColumn id="3" name="Extra"/>'
        f"</tableColumns>"
        f"</table>"
    ).encode()

    part = Part(QUERY_TABLE, query_tables.QUERY_TABLE, qt_xml)
    result = query_tables.reconcile(part, table_xml)
    assert result is not None

    root = ET.fromstring(result.part.data)
    fields_el = root.find(f".//{{{ns}}}queryTableFields")
    assert fields_el is not None
    field_els = fields_el.findall(f"{{{ns}}}queryTableField")
    assert len(field_els) == 2
    assert field_els[1].attrib == {"id": "3", "dataBound": "0", "tableColumnId": "3"}

    deleted_el = root.find(f".//{{{ns}}}queryTableDeletedFields")
    assert deleted_el is not None
    deleted_fields = deleted_el.findall(f"{{{ns}}}deletedField")
    assert [el.attrib["name"] for el in deleted_fields] == ["Qty"]

    # No unnamespaced elements were introduced.
    assert all(el.tag.startswith(f"{{{ns}}}") for el in root.iter())
