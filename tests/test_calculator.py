import sys
from pathlib import Path

import pytest
from mcp.client import Client
from mcp.types import CallToolResult, TextContent
from openpyxl import Workbook, load_workbook

from excel_mcp.config import Settings
from excel_mcp.server import create_server

pytestmark = pytest.mark.anyio


def error_text(result: CallToolResult) -> str:
    assert isinstance(result.content[0], TextContent)
    return result.content[0].text


def workbook(root: Path) -> Path:
    path = root / "sample.xlsx"
    book = Workbook()
    assert book.active is not None
    book.active["A1"] = "=1+1"
    book.save(path)
    return path


def server(root: Path, program: str):
    return create_server(
        Settings(allowed_dirs=[root], calculator_command=(sys.executable, "-c", program))
    )


async def test_calculator_owns_saved_formula_values(tmp_path: Path) -> None:
    path = workbook(tmp_path)
    before = path.read_bytes()
    # An independent calculator reporting 71 where the built-in engine would return 2.
    code = """
import io, sys, zipfile
src = zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read()))
with zipfile.ZipFile(sys.stdout.buffer, "w") as out:
    for name in src.namelist():
        data = src.read(name)
        if name == "xl/worksheets/sheet1.xml":
            data = data.replace(b"<v></v>", b"<v>71</v>").replace(b"<v />", b"<v>71</v>")
        out.writestr(name, data)
"""
    async with Client(server(tmp_path, code)) as client:
        result = await client.call_tool(
            "read_range", {"path": path.name, "sheet": "Sheet", "range": "A1"}
        )
        assert not result.is_error
        assert result.structured_content["values"] == [[71]]
        assert path.read_bytes() == before
        result = await client.call_tool(
            "copy_range",
            {"path": path.name, "sheet": "Sheet", "range": "A1", "at": "B1", "paste": "values"},
        )
        assert not result.is_error
        result = await client.call_tool(
            "read_range", {"path": path.name, "sheet": "Sheet", "range": "B1", "mode": "formulas"}
        )
        assert not result.is_error
        assert result.structured_content["values"] == [[71]]


@pytest.mark.parametrize(
    "program",
    [
        "raise SystemExit(1)",
        "print('not XLSX')",
        "import sys; sys.stdout.buffer.write(sys.stdin.buffer.read())",
    ],
)
async def test_calculator_failure_does_not_fall_back(tmp_path: Path, program: str) -> None:
    path = workbook(tmp_path)
    before = path.read_bytes()
    async with Client(server(tmp_path, program)) as client:
        for tool, options in [
            ("read_range", {"range": "A1"}),
            ("copy_range", {"range": "A1", "at": "B1", "paste": "values"}),
        ]:
            result = await client.call_tool(tool, {"path": path.name, "sheet": "Sheet", **options})
            assert result.is_error
            assert "configured calculator" in error_text(result)
        assert path.read_bytes() == before


async def test_paste_values_preserves_error_type(tmp_path: Path) -> None:
    path = tmp_path / "types.xlsx"
    book = Workbook()
    assert book.active is not None
    book.active["A1"] = "=1/0"
    book.active["A2"] = '="#DIV/0!"'
    book.active["A3"] = '=""'
    book.save(path)
    async with Client(create_server(Settings(allowed_dirs=[tmp_path]))) as client:
        result = await client.call_tool(
            "copy_range",
            {"path": path.name, "sheet": "Sheet", "range": "A1:A3", "at": "B1", "paste": "values"},
        )
        assert not result.is_error, result.content
        edited = await client.call_tool(
            "write_range", {"path": path.name, "sheet": "Sheet", "at": "C3", "rows": [[123]]}
        )
        assert not edited.is_error, edited.content
    actual = load_workbook(path)
    try:
        assert actual.active is not None
        assert actual.active["B1"].data_type == "e"
        assert actual.active["B2"].data_type == "s"
        assert actual.active["B1"].value == actual.active["B2"].value == "#DIV/0!"
        assert actual.active["B3"].data_type == "s"
        assert actual.active["B3"].value == ""
    finally:
        actual.close()


FORMULA_CALCULATOR = """
import io, json, sys, zipfile
mode, *args = sys.argv[1:]
if mode == '--evaluate-formula':
    assert args == ['Sheet', 'A1', '100', '--test-profile']
    print(json.dumps({'steps': [{'expr': 'B1', 'value': '3'},
                                {'expr': 'B1*2', 'value': '71'}], 'more': 0}))
elif mode == '--goal-seek':
    assert args[:3] == ['Sheet', 'A1', 'B1'] and args[4:] == ['--test-profile']
    target = float(args[3])
    if target == 63:
        print(json.dumps({'converged': False, 'value': 3, 'result': 6, 'iterations': 10}))
    else:
        print(json.dumps({'converged': True, 'value': 4, 'result': target, 'iterations': 3}))
else:
    assert mode == '--test-profile' and not args
    src = zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read()))
    with zipfile.ZipFile(sys.stdout.buffer, 'w') as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == 'xl/worksheets/sheet1.xml':
                data = data.replace(b'<v></v>', b'<v>8</v>').replace(b'<v />', b'<v>8</v>')
            dst.writestr(name, data)
"""


async def test_external_formula_tools_preserve_file_until_verified(tmp_path: Path) -> None:
    path = workbook(tmp_path)
    book = load_workbook(path)
    assert book.active is not None
    book.active["A1"] = "=B1*2"
    book.active["B1"] = 3
    book.save(path)
    book.close()
    before = path.read_bytes()
    settings = Settings(
        allowed_dirs=[tmp_path],
        calculator_command=(sys.executable, "-c", FORMULA_CALCULATOR),
        calculator_profiles=(("mac", "--test-profile"),),
    )
    async with Client(create_server(settings)) as client:

        async def invoke(name: str, **arguments: object) -> CallToolResult:
            return await client.call_tool(
                name,
                {"path": path.name, "sheet": "Sheet", **arguments},
                meta={"excel-mcp/calculator-profile": "mac"},
            )

        trace = await invoke("trace_formula", range="A1", direction="evaluate")
        assert not trace.is_error, trace.content
        assert trace.structured_content["steps"][-1] == {"expr": "B1*2", "value": "71"}
        assert path.read_bytes() == before
        missed = await invoke("goal_seek", cell="A1", changing_cell="B1", target=63)
        assert not missed.is_error, missed.content
        assert not missed.structured_content["converged"]
        assert path.read_bytes() == before
        rejected = await invoke("goal_seek", cell="A1", changing_cell="B1", target=12)
        assert rejected.is_error
        assert "could not verify A1" in error_text(rejected)
        assert path.read_bytes() == before
        success = await invoke("goal_seek", cell="A1", changing_cell="B1", target=8)
        assert not success.is_error, success.content
        assert success.structured_content is not None
        assert success.structured_content["value"] == 4
        assert success.structured_content["result"] == 8
    actual = load_workbook(path)
    try:
        assert actual.active is not None
        assert actual.active["A1"].value == "=B1*2"
        assert actual.active["B1"].value == 4
    finally:
        actual.close()


@pytest.mark.parametrize("program", ["raise SystemExit(1)", "print('{}')", "print('not JSON')"])
async def test_external_formula_tools_fail_without_python_fallback(
    tmp_path: Path, program: str
) -> None:
    path = workbook(tmp_path)
    before = path.read_bytes()
    async with Client(server(tmp_path, program)) as client:
        for tool, options in [
            ("goal_seek", {"cell": "A1", "changing_cell": "B1", "target": 5}),
            ("trace_formula", {"range": "A1", "direction": "evaluate"}),
        ]:
            result = await client.call_tool(tool, {"path": path.name, "sheet": "Sheet", **options})
            assert result.is_error
            assert "configured calculator" in error_text(result)
    assert path.read_bytes() == before
