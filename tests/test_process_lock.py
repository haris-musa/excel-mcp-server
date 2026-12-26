"""The folder of the lock files, which no other user may control."""

import os
import sys
import tempfile
from pathlib import Path

import pytest

from excel_mcp.errors import WorkbookError
from excel_mcp.process_lock import process_lock

if sys.platform == "win32":
    pytest.skip("Windows users have their own temporary folder", allow_module_level=True)
assert sys.platform != "win32"  # for the type checker


def test_a_folder_planted_in_the_shared_temporary_folder_does_not_stop_writes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
    planted = tmp_path / f"excel-mcp-locks-{os.getuid()}"
    planted.mkdir(mode=0o500)
    with process_lock(tmp_path / "book.xlsx"):
        assert list(planted.iterdir()) == []


@pytest.mark.parametrize("cache", [None, "", "relative"])
def test_locks_are_private_and_in_the_home_folder(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, cache: str | None
) -> None:
    monkeypatch.setenv("HOME", str(tmp_path))
    if cache is None:
        monkeypatch.delenv("XDG_CACHE_HOME")
    else:
        monkeypatch.setenv("XDG_CACHE_HOME", cache)
    with process_lock(tmp_path / "book.xlsx"):
        folder = tmp_path / ".cache" / "excel-mcp-server" / "locks"
        assert folder.stat().st_mode & 0o777 == 0o700
        assert [file.stat().st_mode & 0o777 for file in folder.iterdir()] == [0o600]


def test_an_unusable_cache_folder_is_reported(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    file = tmp_path / "file"
    file.touch()
    monkeypatch.setenv("XDG_CACHE_HOME", str(file))
    with (
        pytest.raises(WorkbookError, match="Set XDG_CACHE_HOME for the server"),
        process_lock(tmp_path / "book.xlsx"),
    ):
        pass


def test_a_user_without_a_home_folder_is_reported(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def no_home() -> Path:
        raise RuntimeError("Could not determine home directory.")

    monkeypatch.delenv("XDG_CACHE_HOME")
    monkeypatch.setattr(Path, "home", no_home)
    with (
        pytest.raises(WorkbookError, match="no home folder"),
        process_lock(tmp_path / "book.xlsx"),
    ):
        pass
