"""Optional workbook calculation provided by a trusted local executable."""

import io
import subprocess
import tempfile
import zipfile
from contextvars import ContextVar
from dataclasses import dataclass
from pathlib import Path
from typing import BinaryIO, cast

from openpyxl import Workbook, load_workbook
from openpyxl.cell.read_only import ReadOnlyCell
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

from excel_mcp.config import Limits
from excel_mcp.errors import LimitExceededError, WorkbookError
from excel_mcp.zip_limits import check_expansion

calculator_profile: ContextVar[str] = ContextVar("calculator_profile", default="")


active_calculator: ContextVar[tuple["Calculator", Limits] | None] = ContextVar(
    "active_calculator", default=None
)


def calculated_cell(workbook: Workbook, sheet: str, address: str) -> tuple[object, str]:
    """Evaluate a synthetic workbook, such as one pivot calculated field."""
    selection = active_calculator.get()
    assert selection is not None
    calculator, limits = selection
    directory = Path(tempfile.gettempdir())
    with tempfile.TemporaryFile(dir=directory) as source:
        workbook.save(source)
        source.seek(0)
        content = calculator.calculate(source, directory, limits)
    output = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    try:
        cell = cast(ReadOnlyCell, cast(ReadOnlyWorksheet, output[sheet])[address])
        return cell.value, cell.data_type
    finally:
        output.close()


@dataclass(frozen=True)
class Calculator:
    """Read an XLSX from stdin and return the recalculated XLSX on stdout."""

    command: tuple[str, ...]
    timeout: float = 45
    profiles: tuple[tuple[str, str], ...] = ()

    def calculate(self, source: BinaryIO, directory: Path, limits: Limits) -> bytes:
        profile = calculator_profile.get()
        arguments = dict(self.profiles)
        if profile and profile not in arguments:
            raise WorkbookError("The requested calculation profile is unavailable.")
        command = self.command + ((arguments[profile],) if profile else ())
        with tempfile.TemporaryFile(dir=directory) as output:
            try:
                subprocess.run(
                    command,
                    stdin=source,
                    stdout=output,
                    stderr=subprocess.DEVNULL,
                    cwd=directory,
                    timeout=self.timeout,
                    check=True,
                )
            except subprocess.TimeoutExpired:
                raise WorkbookError("The configured calculator timed out.") from None
            except (subprocess.CalledProcessError, OSError):
                raise WorkbookError(
                    "The configured calculator could not recalculate this workbook. "
                    "Check its formula and workbook support before retrying."
                ) from None
            if output.tell() > limits.max_file_bytes:
                raise LimitExceededError("The recalculated workbook exceeds the file size limit.")
            try:
                output.seek(0)
                with zipfile.ZipFile(output) as archive:
                    check_expansion(archive.infolist(), limits)
                    if "[Content_Types].xml" not in archive.namelist():
                        raise zipfile.BadZipFile()
            except zipfile.BadZipFile:
                raise WorkbookError(
                    "The configured calculator did not return an Excel workbook."
                ) from None
            output.seek(0)
            return output.read(limits.max_file_bytes + 1)
