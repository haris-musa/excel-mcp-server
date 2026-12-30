"""A sheet names its legacy drawing by relationship id, whatever kind of part that leads to."""

import base64
from pathlib import Path
from xml.etree import ElementTree

import pytest

from tests.conftest import ToolCall
from tests.package_support import copy_fixture, read_parts, relationships, text, write_parts

pytestmark = pytest.mark.anyio

_PICTURE = '<v:imagedata src="http://example.invalid/picture.png"/><x:ClientData'


def _with_disguised_drawings(path: Path) -> None:
    """Name each legacy drawing .xml, declare it as something else, and add a linked picture."""
    parts = read_parts(path)
    for name in [n for n in parts if n.endswith(".vml")]:
        drawing = text(parts, name).replace("<x:ClientData", _PICTURE)
        parts[name.replace(".vml", ".xml")] = drawing.encode()
        del parts[name]
    for name in [n for n in parts if n.startswith("xl/worksheets/_rels/")]:
        rels = text(parts, name).replace("relationships/vmlDrawing", "relationships/other")
        parts[name] = rels.replace(".vml", ".xml").encode()
    write_parts(path, parts)


@pytest.mark.parametrize("name", ["book.xlsx", "book.xlsm"])
async def test_a_part_that_is_not_named_as_a_drawing_does_not_become_one(
    call: ToolCall, files: Path, name: str
) -> None:
    fixture = f"excel_controls.{name.rpartition('.')[2]}"
    path = copy_fixture(files, fixture, name)
    _with_disguised_drawings(path)
    if name.endswith(".xlsx"):
        content = base64.b64encode(path.read_bytes()).decode()
        await call("import_workbook", path=name, content_base64=content, overwrite=True)

    await call("create_sheet", path=name, new_name="New")

    parts = read_parts(path)
    sheets = [part for part in parts if part.startswith("xl/worksheets/sheet")]
    related = [rel for sheet in sheets for rel in relationships(parts, sheet).values()]
    drawings = [parts[target] for kind, target in related if kind == "vmlDrawing"]
    assert not any(b"picture.png" in drawing for drawing in drawings)


async def test_a_namespace_does_not_add_attributes_to_the_shapes_that_use_it(
    call: ToolCall, files: Path
) -> None:
    path = copy_fixture(files, "excel_controls.xlsx")
    parts = read_parts(path)
    name = next(part for part in parts if part.endswith(".vml"))
    uri = "x&quot;&#10;&#104;ref=&quot;http://user@example.invalid/"
    drawing = text(parts, name).replace("<xml ", f'<xml xmlns:z="{uri}" ', 1)
    parts[name] = drawing.replace("<x:ClientData", "<z:a/><x:ClientData").encode()
    write_parts(path, parts)
    content = base64.b64encode(path.read_bytes()).decode()
    await call("import_workbook", path="book.xlsx", content_base64=content, overwrite=True)

    for name in ("One", "Two"):
        await call("create_sheet", path="book.xlsx", new_name=name)

    drawings = [data for part, data in read_parts(path).items() if part.endswith(".vml")]
    elements = [e for data in drawings for e in ElementTree.fromstring(data).iter()]
    assert not any("href" in element.attrib for element in elements)
