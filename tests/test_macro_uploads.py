"""Macro workbooks are stored only when the server may write VBA."""

import base64
from pathlib import Path

import pytest
from mcp import Client

from tests.conftest import ToolCall, server_for
from tests.package_support import read_parts, write_parts

pytestmark = pytest.mark.anyio

FIXTURES = Path(__file__).parent / "fixtures"


def _encoded(path: Path) -> str:
    return base64.b64encode(path.read_bytes()).decode()


def _renamed_project(files: Path, part: str) -> str:
    """A macro workbook whose VBA project has another name, encoded for an upload."""
    parts = read_parts(FIXTURES / "macro01.xlsm")
    parts[part] = parts.pop("xl/vbaProject.bin")
    rels = "xl/_rels/workbook.xml.rels"
    parts[rels] = parts[rels].replace(b"vbaProject.bin", part.rpartition("/")[2].encode())
    path = files / "renamed.zip"
    write_parts(path, parts)
    content = _encoded(path)
    path.unlink()
    return content


@pytest.mark.parametrize("name", ["evil.xlsm", "evil.xltm", "EVIL.XLSM"])
async def test_macro_workbooks_cannot_be_imported_without_vba_writing(
    call_error: ToolCall, files: Path, name: str
) -> None:
    content = _encoded(FIXTURES / "macro01.xlsm")
    message = await call_error("import_workbook", path=name, content_base64=content)
    assert "--allow-vba-write" in message
    assert not list(files.iterdir())


async def test_macro_free_uploads_follow_the_same_rule_as_create(
    call_error: ToolCall, sample: Path
) -> None:
    content = _encoded(sample)
    message = await call_error(
        "import_workbook", path="plain.xlsm", content_base64=content, overwrite=True
    )
    assert "--allow-vba-write" in message


async def test_macros_are_dropped_from_uploads_to_plain_workbooks(
    call: ToolCall, files: Path
) -> None:
    content = _encoded(FIXTURES / "macro01.xlsm")
    await call("import_workbook", path="plain.xlsx", content_base64=content)
    assert not [name for name in read_parts(files / "plain.xlsx") if "vbaProject" in name]


@pytest.mark.parametrize("part", ["xl/vbaproject.bin", "XL/VBAPROJECT.BIN"])
async def test_macros_are_dropped_whatever_the_case_of_their_name(
    call: ToolCall, files: Path, part: str
) -> None:
    await call("import_workbook", path="plain.xlsx", content_base64=_renamed_project(files, part))
    parts = read_parts(files / "plain.xlsx")
    assert not [name for name in parts if "vbaproject" in name.casefold()]
    assert b"vbaproject" not in parts["xl/_rels/workbook.xml.rels"].lower()
    assert b"vbaproject" not in parts["[Content_Types].xml"].lower()


@pytest.mark.parametrize("part", ["xl/macros.bin", "xl/vba%50roject.bin", "xl/x-vbaProject.bin"])
async def test_macros_under_another_name_are_refused(
    call_error: ToolCall, files: Path, part: str
) -> None:
    content = _renamed_project(files, part)
    message = await call_error("import_workbook", path="plain.xlsx", content_base64=content)
    assert "not in vbaProject.bin" in message
    assert not (files / "plain.xlsx").exists()


async def test_macro_uploads_are_stored_when_vba_writing_is_allowed(files: Path) -> None:
    async with Client(server_for([files], allow_vba_write=True)) as client:
        result = await client.call_tool(
            "import_workbook",
            {"path": "ok.xlsm", "content_base64": _encoded(FIXTURES / "macro01.xlsm")},
        )
    assert not result.is_error
    assert "xl/vbaProject.bin" in read_parts(files / "ok.xlsm")
