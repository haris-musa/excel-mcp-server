"""A lock on a file that other server processes respect too."""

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

    _OPEN_FLAGS = os.O_CREAT | os.O_RDWR | os.O_NOFOLLOW

    def _acquire(handle: int) -> None:
        fcntl.flock(handle, fcntl.LOCK_EX)

    def _release(handle: int) -> None:
        fcntl.flock(handle, fcntl.LOCK_UN)

    def _folder() -> Path:
        return Path(tempfile.gettempdir()) / f"excel-mcp-locks-{os.getuid()}"


@contextmanager
def process_lock(path: Path) -> Iterator[None]:
    """Wait for, then hold, the lock on ``path``, a resolved path.

    The lock is on a file in the temporary folder: saving replaces the workbook itself, which
    would leave the next process with a lock on the file that is gone.
    """
    name = hashlib.sha256(os.path.normcase(path).encode(errors="surrogateescape")).hexdigest()
    try:
        folder = _folder()
        folder.mkdir(mode=0o700, exist_ok=True)
        handle = os.open(folder / f"{name}.lock", _OPEN_FLAGS, 0o600)
    except OSError as error:
        raise WorkbookError(
            f"Could not lock the file for writing in the temporary folder: {error.strerror}."
        ) from None
    try:
        _acquire(handle)
        try:
            yield
        finally:
            _release(handle)
    finally:
        os.close(handle)
