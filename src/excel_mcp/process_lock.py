"""A lock on a file that other server processes respect too."""

import errno
import hashlib
import os
import sys
import tempfile
import time
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path

from excel_mcp.errors import WorkbookError

if sys.platform == "win32":
    import msvcrt

    _FOLDER_VARIABLE = "TEMP"
    _OPEN_FLAGS = os.O_CREAT | os.O_RDWR

    def _acquire(handle: int) -> None:
        # The blocking mode of msvcrt only looks once a second and gives up after ten.
        while True:
            try:
                msvcrt.locking(handle, msvcrt.LK_NBLCK, 1)
                return
            except PermissionError:
                time.sleep(0.02)

    def _release(handle: int) -> None:
        msvcrt.locking(handle, msvcrt.LK_UNLCK, 1)

    def _folder() -> Path:
        return Path(tempfile.gettempdir()) / "excel-mcp-locks"

else:
    import fcntl

    _FOLDER_VARIABLE = "XDG_CACHE_HOME"
    _OPEN_FLAGS = os.O_CREAT | os.O_RDWR | os.O_NOFOLLOW

    def _acquire(handle: int) -> None:
        fcntl.flock(handle, fcntl.LOCK_EX)

    def _release(handle: int) -> None:
        fcntl.flock(handle, fcntl.LOCK_UN)

    def _folder() -> Path:
        # Not in the temporary folder: another user could create the lock folder there first
        # and stop every write.
        cache = Path(os.environ.get("XDG_CACHE_HOME", ""))
        if not cache.is_absolute():  # unset, or to be ignored by the XDG specification
            cache = _home() / ".cache"
        return cache / "excel-mcp-server" / "locks"

    def _home() -> Path:
        try:
            return Path.home()
        except RuntimeError:
            raise FileNotFoundError(errno.ENOENT, "The server's user has no home folder") from None


def _open_locked(name: str) -> int:
    folder = _folder()
    folder.mkdir(mode=0o700, parents=True, exist_ok=True)
    handle = os.open(folder / f"{name}.lock", _OPEN_FLAGS, 0o600)
    try:
        _acquire(handle)
    except OSError:
        os.close(handle)
        raise
    return handle


@contextmanager
def process_lock(path: Path) -> Iterator[None]:
    """Wait for, then hold, the lock on ``path``, a resolved path.

    The lock is on a file in a folder of its own: saving replaces the workbook itself, which
    would leave the next process with a lock on the file that is gone.
    """
    name = hashlib.sha256(os.path.normcase(path).encode(errors="surrogateescape")).hexdigest()
    try:
        handle = _open_locked(name)
    except OSError as error:
        raise WorkbookError(
            f"Could not lock the file for writing: {error.strerror}. Set {_FOLDER_VARIABLE} for "
            "the server to a folder that only its user can write to."
        ) from None
    try:
        yield
    finally:
        try:
            _release(handle)
        finally:
            os.close(handle)
