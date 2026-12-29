import dataclasses
import functools
import io
import os
from collections.abc import AsyncIterator, Callable, Coroutine, Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

import pytest
from mcp import Client
from mcp.server import MCPServer
from mcp.types import CallToolResult, TextContent
from openpyxl import Workbook

import excel_mcp.server as server_module
from excel_mcp import lazy_edit, lazy_workbook
from excel_mcp.config import Limits, Settings
from excel_mcp.paths import PathPolicy
from excel_mcp.server import create_server
from excel_mcp.workspace import Workspace

ToolCall = Callable[..., Coroutine[Any, Any, Any]]


@contextmanager
def lazily(monkeypatch: pytest.MonkeyPatch) -> Iterator[None]:
    """Every sheet is edited and read as a large one, in blocks of four rows."""
    with monkeypatch.context() as context:
        context.setattr(lazy_edit, "LAZY_SHEET_BYTES", 0)
        context.setattr(lazy_edit, "BLOCK_ROWS", 4)
        context.setattr(lazy_workbook, "BLOCK_ROWS", 4)
        yield


def pytest_addoption(parser: pytest.Parser) -> None:
    parser.addoption(
        "--lazy-sheets",
        action="store_true",
        help="Run every test with all sheets taken through the large-sheet path.",
    )


def pytest_collection_modifyitems(items: list[pytest.Item]) -> None:
    """Keep the part of the tests that CI asks for, such as 1/2."""
    part, total = os.environ.get("TEST_SHARD", "1/1").split("/")
    items[:] = items[int(part) - 1 :: int(total)]


@pytest.fixture(autouse=True, scope="session")
def lock_folder(tmp_path_factory: pytest.TempPathFactory) -> Iterator[None]:
    """Keep the lock files of the tests out of the user's own cache folder."""
    with pytest.MonkeyPatch.context() as context:
        context.setenv("XDG_CACHE_HOME", str(tmp_path_factory.mktemp("cache")))
        yield


@pytest.fixture(autouse=True)
def forced_lazy_sheets(
    request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch
) -> Iterator[None]:
    if request.config.getoption("--lazy-sheets"):
        with lazily(monkeypatch):
            yield
    else:
        yield


def error_text(result: CallToolResult) -> str:
    content = result.content[0]
    assert isinstance(content, TextContent)
    return content.text


@pytest.fixture
def anyio_backend() -> str:
    return "asyncio"


@pytest.fixture
def files(tmp_path: Path) -> Path:
    directory = tmp_path / "files"
    directory.mkdir()
    return directory


@functools.lru_cache(maxsize=1)
def _sample_bytes() -> bytes:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    for row in [
        ["Region", "Product", "Units", "Price"],
        ["North", "Apples", 10, 1.5],
        ["South", "Apples", 5, 1.5],
        ["North", "Pears", 7, 2.0],
        ["South", "Pears", 3, 2.0],
    ]:
        sheet.append(row)
    workbook.create_sheet("Report")
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


@pytest.fixture
def sample(files: Path) -> Path:
    """A workbook with a small sales table on 'Data' and an empty 'Report' sheet."""
    path = files / "sales.xlsx"
    path.write_bytes(_sample_bytes())
    return path


class _ReusableServer:
    """One MCPServer per worker whose workspace is re-pointed at each test's own folder."""

    def __init__(self, *, allow_vba_write: bool = False) -> None:
        captured: list[Workspace] = []
        original = server_module.Workspace  # pyright: ignore[reportPrivateImportUsage]

        def capture(*args: Any, **kwargs: Any) -> Workspace:
            workspace = original(*args, **kwargs)
            captured.append(workspace)
            return workspace

        with pytest.MonkeyPatch.context() as context:
            context.setattr(server_module, "Workspace", capture)
            self.settings = Settings(allow_vba_write=allow_vba_write)
            self.server = create_server(self.settings)
        assert len(captured) == 1
        self.workspace = captured[0]

    def configure(self, allowed_dirs: list[Path], limits: Limits | None = None) -> MCPServer:
        paths = PathPolicy(allowed_dirs)
        self.workspace.paths = paths
        target_limits = limits or Limits()
        # Mutate in place because csv_tools and data_tools bind workspace.limits at register time.
        for item in dataclasses.fields(Limits):
            object.__setattr__(self.workspace.limits, item.name, getattr(target_limits, item.name))
        self.server._lowlevel_server.instructions = server_module._instructions(  # pyright: ignore[reportPrivateUsage]
            self.settings, paths, None
        )
        return self.server


@functools.lru_cache(maxsize=4)
def _reusable_server(allow_vba_write: bool, custom_limits: bool) -> _ReusableServer:
    del custom_limits
    return _ReusableServer(allow_vba_write=allow_vba_write)


def server_for(
    allowed_dirs: list[Path], *, limits: Limits | None = None, allow_vba_write: bool = False
) -> MCPServer:
    """A worker-reused server configured for this test's allowed directories and limits."""
    return _reusable_server(allow_vba_write, limits is not None).configure(allowed_dirs, limits)


@pytest.fixture
async def client(files: Path) -> AsyncIterator[Client]:
    server = server_for([files])
    async with Client(server) as connected:
        yield connected


@pytest.fixture
def call(client: Client) -> ToolCall:
    """Call a tool and return its structured result, failing the test on a tool error."""

    async def run(tool: str, /, **arguments: Any) -> Any:
        result = await client.call_tool(tool, arguments)
        assert not result.is_error, result.content
        structured = result.structured_content
        if structured is None:
            return error_text(result)
        if isinstance(structured, dict) and set(structured) == {"result"}:
            return structured["result"]
        return structured

    return run


@pytest.fixture
def call_error(client: Client) -> Callable[..., Coroutine[Any, Any, str]]:
    """Call a tool that must fail and return the error text."""

    async def run(tool: str, /, **arguments: Any) -> str:
        result = await client.call_tool(tool, arguments)
        assert result.is_error, result.structured_content
        return error_text(result)

    return run
