"""Opening and saving workbooks safely."""

import io
import os
import tempfile
import threading
import time
import zipfile
import zlib
from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from pathlib import Path
from typing import BinaryIO, TypeVar, cast
from xml.etree.ElementTree import ParseError

from openpyxl import Workbook, load_workbook
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet._read_only import ReadOnlyWorksheet
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp import (
    builtin_formats,
    cell_budget,
    chart_roundtrip,
    date_cells,
    drawing_budget,
    inline_text,
    lazy_edit,
    macros,
    package,
    shared_translator,
    xml_space,
)
from excel_mcp.cell_budget import CellBudget
from excel_mcp.config import Limits
from excel_mcp.drawing_budget import counting_drawings
from excel_mcp.errors import (
    ExcelMCPError,
    InvalidArgumentError,
    LimitExceededError,
    SheetNotFoundError,
    WorkbookError,
    WorkbookExistsError,
    WorkbookNotFoundError,
)
from excel_mcp.lazy_edit import LazyEdit
from excel_mcp.lazy_workbook import Parts, held_cells, install_fast_dimensions, load_lazy
from excel_mcp.package import lazy_records
from excel_mcp.paths import BINARY_SUFFIXES, MACRO_SUFFIXES, TEMPLATE_SUFFIXES, PathPolicy
from excel_mcp.process_lock import process_lock
from excel_mcp.values import text_length
from excel_mcp.xlsb import DamagedError, is_binary_package, load_binary
from excel_mcp.zip_limits import check_expansion, too_large

_REPLACE_SECONDS = 1.0
NO_SHEETS = (
    "has no sheets that can be read here. If it was saved as 'Strict Open XML Spreadsheet', save "
    "it in Excel as an ordinary Excel Workbook (.xlsx)."
)
MAX_IMAGE_BYTES = 10 * 1024 * 1024
# The cells loaded by the edit this call is part of, which reads it makes for results share.
_edit_budget: ContextVar[CellBudget | None] = ContextVar("edit_budget", default=None)
Sheet = TypeVar("Sheet")


class Workspace:
    """Resolves client paths and gives access to workbooks within the limits.

    Changes are serialized: tools run in parallel threads, and each edit loads
    and saves the whole file, so concurrent edits would otherwise lose data.
    """

    def __init__(self, paths: PathPolicy, limits: Limits, allow_macro_workbooks: bool) -> None:
        builtin_formats.install()
        chart_roundtrip.install()
        date_cells.install()
        drawing_budget.install()
        inline_text.install()
        shared_translator.install()
        lazy_records.install()
        xml_space.install()
        install_fast_dimensions()
        self.paths = paths
        self.limits = limits
        self.allow_macro_workbooks = allow_macro_workbooks
        self._write_lock = threading.Lock()

    def resolve(self, raw_path: str) -> Path:
        return self.paths.resolve(raw_path)

    def resolve_existing(self, raw_path: str) -> Path:
        return self._check_existing(self.resolve(raw_path))

    def resolve_readable(self, raw_path: str) -> Path:
        """`resolve_existing`, also for .xlsb files, which only some readers can open."""
        return self._check_existing(self.paths.resolve_readable(raw_path))

    def is_binary(self, raw_path: str) -> bool:
        """Whether this is an .xlsb workbook, of which only the saved values are read."""
        return self.paths.resolve_readable(raw_path).suffix.lower() in BINARY_SUFFIXES

    def _check_existing(self, path: Path) -> Path:
        if not path.is_file():
            raise WorkbookNotFoundError(f"Workbook {self.display(path)} does not exist.")
        size = path.stat().st_size
        if size > self.limits.max_file_bytes:
            raise LimitExceededError(
                f"Workbook is {size:,} bytes; the limit is {self.limits.max_file_bytes:,}."
            )
        self._check_expansion(path)
        return path

    def _check_expansion(self, path: Path) -> None:
        if not zipfile.is_zipfile(path):
            return
        try:
            with zipfile.ZipFile(path) as archive:
                check_expansion(archive.infolist(), self.limits)
        except zipfile.BadZipFile:
            raise WorkbookError(f"{self.display(path)} is a damaged zip file.") from None

    def read_image(self, raw_path: str) -> bytes:
        """Read an image file confined like workbooks; its content is checked by the caller."""
        path = self.paths.resolve_image(raw_path)
        if not path.is_file():
            raise InvalidArgumentError(f"Image {self.display(path)} does not exist.")
        size = path.stat().st_size
        if size > MAX_IMAGE_BYTES:
            raise LimitExceededError(
                f"Image is {size:,} bytes; the limit is {MAX_IMAGE_BYTES:,}. Use a smaller image."
            )
        return path.read_bytes()

    def resolve_csv_existing(self, raw_path: str) -> Path:
        """Resolve a CSV file to read, within the file size limit."""
        path = self.paths.resolve_csv(raw_path)
        if not path.is_file():
            raise InvalidArgumentError(f"CSV file {self.display(path)} does not exist.")
        size = path.stat().st_size
        if size > self.limits.max_file_bytes:
            raise LimitExceededError(
                f"CSV file is {size:,} bytes; the limit is {self.limits.max_file_bytes:,}."
            )
        return path

    def store_csv(self, raw_path: str, content: bytes, *, overwrite: bool) -> Path:
        path = self.paths.resolve_csv(raw_path)
        with self._writing(path):
            self._check_overwrite(path, overwrite)
            write_atomically(path, content)
        return path

    def resolve_directory(self, raw_path: str) -> Path:
        return self.paths.resolve_directory(raw_path)

    def display(self, path: Path) -> str:
        return self.paths.display(path)

    @contextmanager
    def read(self, raw_path: str) -> Iterator[Workbook]:
        """Open a workbook as `edit` does, for readers of everything on a sheet but its cells;
        changes are never saved. The rows of a large sheet are parsed only where needed.
        """
        path = self.resolve_existing(raw_path)
        workbook, _ = self._load_for_edit(path, self._budget())
        package.capture(path, workbook, self.limits.max_file_bytes)
        try:
            with self._damage_as_error(path):
                yield workbook
        finally:
            close_workbook(workbook)

    @contextmanager
    def read_lazy(self, raw_path: str) -> Iterator[tuple[Workbook, Workbook]]:
        """Open a workbook as its stored results and its formulas, parsing cells when needed.

        For calculating some of a large sheet's formulas: only the rows that are asked for are
        read, so the cells they use are the only ones that cost anything. Changes are never saved.
        """
        path = self.resolve_existing(raw_path)
        self._check_zip(path)
        parts: Parts = {}
        budget = self._budget()
        try:
            with counting_drawings(budget):
                stored = load_lazy(path, parts, budget, data_only=True)
                formulas = load_lazy(path, parts, budget, data_only=False)
        except Exception as error:
            raise self._unreadable(path, error) from None
        try:
            with self._damage_as_error(path):
                yield stored, formulas
        finally:
            close_workbook(stored)
            close_workbook(formulas)

    @contextmanager
    def stream(self, raw_path: str, *, data_only: bool = False) -> Iterator[Workbook]:
        """Open a workbook for streaming reads, which use constant memory on huge sheets.

        Its worksheets are openpyxl read-only views: they hold only cell values (no
        formatting, merged ranges, tables or charts) and re-parse the sheet on each pass.
        Of an .xlsb workbook only stored results can be read (``data_only``).
        """
        path = self.resolve_readable(raw_path)
        if path.suffix.lower() in BINARY_SUFFIXES:
            yield from self._stream_binary(path, data_only=data_only)
            return
        budget = CellBudget(self.limits.max_loaded_cells)
        if not data_only:  # stored results are read as they are, without translating formulas
            self._check_zip(path)
            try:
                cell_budget.check_workbook(path, budget, cells=False)
            except Exception as error:
                raise self._unreadable(path, error) from None
        with path.open("rb") as handle:  # openpyxl does not close a file it opened itself on error
            workbook = self._load(path, handle, budget, data_only=data_only, stream=True)
            try:
                with self._damage_as_error(path):
                    yield workbook
            finally:
                close_workbook(workbook)

    def _stream_binary(self, path: Path, *, data_only: bool) -> Iterator[Workbook]:
        if not data_only:
            raise InvalidArgumentError(
                f"The formulas of {self.display(path)} cannot be shown, because .xlsb files "
                "store them compiled. Use mode='values' for their saved results, or save the "
                "workbook as .xlsx in Excel."
            )
        self._check_zip(path)
        try:
            workbook = load_binary(path)
        except Exception as error:
            raise self._unreadable(path, error) from None
        try:
            with self._damage_as_error(path):
                yield workbook
        finally:
            close_workbook(workbook)

    @contextmanager
    def edit(self, raw_path: str) -> Iterator[Workbook]:
        """Open a workbook and save it only if the block finishes without error."""
        with self._writing(self.resolve(raw_path)):
            path = self.resolve_existing(raw_path)
            budget = CellBudget(self.limits.max_loaded_cells)
            workbook, lazy = self._load_for_edit(path, budget)
            package.capture(path, workbook, self.limits.max_file_bytes)
            workbook.calculation = workbook.calculation or CalcProperties()
            workbook.calculation.fullCalcOnLoad = True
            token = _edit_budget.set(budget)
            try:
                with self._damage_as_error(path):
                    yield workbook
                # Imported here because the calculator imports this module.
                from excel_mcp.operations.results import store_results
                from excel_mcp.operations.spill import refresh_spills
                from excel_mcp.operations.table_headers import rename_changed_columns
                from excel_mcp.operations.this_row import store_this_row_references

                store_this_row_references(workbook)
                rename_changed_columns(workbook)
                unknown = refresh_spills(workbook, self.limits)
                if lazy is None:  # the rows of a large sheet that were not parsed are unknown
                    store_results(workbook, unknown)
                _pin_hyperlinks(workbook)
                _check_text_size(workbook, self.limits)
                save_atomically(workbook, path, self.limits, lazy)
            finally:
                _edit_budget.reset(token)
                close_workbook(workbook)

    def create(self, raw_path: str, sheets: list[str], *, overwrite: bool) -> Path:
        path = self.resolve(raw_path)
        macro_enabled = path.suffix.lower() in MACRO_SUFFIXES
        self._check_macro_target(path, "New workbooks cannot contain macros")
        workbook = Workbook()
        workbook.properties.creator = None
        workbook.worksheets[0].title = sheets[0]
        for name in sheets[1:]:
            workbook.create_sheet(name)
        workbook.template = path.suffix.lower() in TEMPLATE_SUFFIXES
        if macro_enabled:
            macros.store_project(workbook, macros.new_project(workbook))
        with self._writing(path):
            try:
                self._check_overwrite(path, overwrite)
                save_atomically(workbook, path, self.limits)
            finally:
                close_workbook(workbook)
        return path

    def store(self, raw_path: str, content: bytes, *, overwrite: bool) -> Path:
        """Save uploaded workbook bytes as a file, without macros unless the file may hold them.

        Macro-enabled targets need VBA writing, whatever the upload holds, as in `create`.
        """
        path = self.resolve(raw_path)
        if path.suffix.lower() in MACRO_SUFFIXES:
            self._check_macro_target(path, "Uploads cannot be stored as macro-enabled workbooks")
        else:
            content = macros.without_macros(content)
        with self._writing(path):
            self._check_overwrite(path, overwrite)
            write_atomically(path, content)
        return path

    @contextmanager
    def _writing(self, path: Path) -> Iterator[None]:
        """Let one edit at a time through, here and in other server processes."""
        with self._write_lock, process_lock(path):
            yield

    def _check_macro_target(self, path: Path, problem: str) -> None:
        if path.suffix.lower() in MACRO_SUFFIXES and not self.allow_macro_workbooks:
            raise InvalidArgumentError(
                f"{problem} unless the server is started with --allow-vba-write. "
                "Use an .xlsx or .xltx file instead."
            )

    def _check_overwrite(self, path: Path, overwrite: bool) -> None:
        if path.exists() and not overwrite:
            raise WorkbookExistsError(
                f"{self.display(path)} already exists. Pass overwrite=true to replace it."
            )

    def _load(
        self,
        path: Path,
        handle: BinaryIO,
        budget: CellBudget,
        *,
        data_only: bool,
        stream: bool = False,
    ) -> Workbook:
        self._check_zip(path)
        try:
            with counting_drawings(budget):
                workbook = load_workbook(
                    handle,
                    data_only=data_only,
                    read_only=stream,
                    rich_text=not stream,
                    keep_vba=not stream and path.suffix.lower() in MACRO_SUFFIXES,
                )
        except Exception as error:
            raise self._unreadable(path, error) from None
        self._require_sheets(path, workbook)
        return workbook

    def _require_sheets(self, path: Path, workbook: Workbook) -> None:
        if not workbook.sheetnames:
            close_workbook(workbook)
            raise WorkbookError(f"{self.display(path)} {NO_SHEETS}")

    def _budget(self) -> CellBudget:
        """The budget of the edit that this call is part of, or else a new one."""
        return _edit_budget.get() or CellBudget(self.limits.max_loaded_cells)

    @inline_text.preserve()
    def _load_for_edit(self, path: Path, budget: CellBudget) -> tuple[Workbook, LazyEdit | None]:
        """Load for editing; a large sheet's rows are parsed only as far as the edit looks."""
        self._check_zip(path)
        if path.suffix.lower() in MACRO_SUFFIXES or not lazy_edit.has_large_sheet(path):
            try:
                cell_budget.check_workbook(path, budget)
            except Exception as error:
                raise self._unreadable(path, error) from None
            with path.open("rb") as handle:
                return self._load(path, handle, budget, data_only=False), None
        try:
            with counting_drawings(budget):
                workbook, lazy = lazy_edit.load(path, budget)
        except Exception as error:
            raise self._unreadable(path, error) from None
        self._require_sheets(path, workbook)
        return workbook, lazy

    def _check_zip(self, path: Path) -> None:
        if not zipfile.is_zipfile(path):
            raise WorkbookError(
                f"{self.display(path)} is not an Excel workbook. Only .xlsx/.xlsm files, "
                "and .xlsb files for reading, are supported; legacy .xls and CSV files must be "
                "converted first."
            )
        if path.suffix.lower() not in BINARY_SUFFIXES and is_binary_package(path):
            raise WorkbookError(
                f"{self.display(path)} is a binary workbook with the wrong extension. Rename it to "
                ".xlsb to read its values, or save it as .xlsx in Excel."
            )

    @contextmanager
    def _damage_as_error(self, path: Path) -> Iterator[None]:
        """Parts are parsed as sheets are read, so damage surfaces after the workbook is open."""
        try:
            yield
        except (ParseError, zipfile.BadZipFile, zlib.error, EOFError, DamagedError) as error:
            raise self._unreadable(path, error) from None

    def _unreadable(self, path: Path, error: Exception) -> ExcelMCPError:
        if isinstance(error, ExcelMCPError):
            return error
        # openpyxl raises many different exception types for damaged files.
        return WorkbookError(
            f"{self.display(path)} could not be opened as an Excel workbook ({error})."
        )


def save_atomically(
    workbook: Workbook, path: Path, limits: Limits, lazy: LazyEdit | None = None
) -> None:
    """Serialize the workbook in memory, then write it atomically.

    A result larger than the size limit is refused, because the server could not open it again.
    """
    buffer = io.BytesIO()
    try:
        package.prepare(workbook)
        if lazy:
            lazy.freeze(workbook)
        workbook.save(buffer)
    except Exception as error:
        # openpyxl reports invalid workbook states with many exception types.
        raise WorkbookError(f"Could not save the workbook: {error}") from None
    content = package.apply(workbook, buffer.getvalue())
    if lazy:
        content = lazy.merge(workbook, content)
    if len(content) > limits.max_file_bytes:
        raise LimitExceededError(
            f"The saved workbook would be {len(content):,} bytes; the limit is "
            f"{limits.max_file_bytes:,}. The file was not changed."
        )
    with zipfile.ZipFile(io.BytesIO(content)) as saved:
        check_expansion(saved.infolist(), limits)
    write_atomically(path, content)


def _check_text_size(workbook: Workbook, limits: Limits) -> None:
    """Refuse text that saving would write out beyond what the server can open again.

    A file stores a text once however many cells hold it, but saving writes it in every cell,
    so a copy, a fill or any edit of such a workbook can be far larger than the file. This is
    counted before anything is written.
    """
    characters = sum(
        text_length(cell.value)
        for sheet in workbook.worksheets
        for cell in held_cells(sheet).values()
    )
    if characters > limits.max_unpacked_bytes:
        raise too_large(limits)


def write_atomically(path: Path, content: bytes) -> None:
    """Write to a new temporary file next to the target, then swap it in.

    mkstemp creates the file exclusively, so a symlink planted at the temporary
    name cannot redirect the write, and a failed write leaves the target intact.
    """
    path.parent.mkdir(parents=True, exist_ok=True)
    handle, temp_name = tempfile.mkstemp(dir=path.parent, prefix=".~", suffix=".tmp")
    temp_path = Path(temp_name)
    try:
        with os.fdopen(handle, "wb") as file:
            file.write(content)
        _swap_in(temp_path, path)
    except OSError as error:
        raise WorkbookError(f"Could not save the workbook: {error.strerror}.") from None
    finally:
        temp_path.unlink(missing_ok=True)


def _swap_in(temp_path: Path, path: Path) -> None:
    """Replace ``path``. Windows refuses while a virus scanner or indexer has the file open,
    which it does for a moment after each save, so a refusal only counts if it lasts."""
    deadline = time.monotonic() + _REPLACE_SECONDS
    while True:
        try:
            temp_path.replace(path)
            return
        except PermissionError:
            if os.name != "nt" or time.monotonic() > deadline:
                raise
            time.sleep(0.02)


def close_workbook(workbook: Workbook) -> None:
    workbook.close()
    # openpyxl keeps macro parts in an in-memory zip that it never closes.
    if workbook.vba_archive:
        workbook.vba_archive.close()


def _pin_hyperlinks(workbook: Workbook) -> None:
    """Point each link at the cell that holds it now.

    openpyxl keeps the address a link had when it was read, so inserting or deleting rows
    or columns would leave links on the cells that took their place.
    """
    for sheet in worksheets(workbook):
        for cell in held_cells(sheet).values():
            if cell.hyperlink:
                cell.hyperlink.ref = cell.coordinate


def get_sheet(workbook: Workbook, name: str) -> Worksheet:
    return _find_sheet(workbook, name, Worksheet)


def get_streamed_sheet(workbook: Workbook, name: str) -> ReadOnlyWorksheet:
    return _find_sheet(workbook, name, ReadOnlyWorksheet)


def worksheets(workbook: Workbook) -> list[Worksheet]:
    """The workbook's worksheets, leaving out chart sheets."""
    return [sheet for sheet in workbook.worksheets if isinstance(sheet, Worksheet)]


def streamed_worksheets(workbook: Workbook) -> list[ReadOnlyWorksheet]:
    return [sheet for sheet in workbook.worksheets if isinstance(sheet, ReadOnlyWorksheet)]


def _find_sheet(workbook: Workbook, name: str, kind: type[Sheet]) -> Sheet:
    if name not in workbook.sheetnames:
        raise SheetNotFoundError(name, workbook.sheetnames)
    sheet = workbook[name]
    if not isinstance(sheet, kind):
        available = [sheet.title for sheet in workbook.worksheets if isinstance(sheet, kind)]
        raise SheetNotFoundError(name, available)
    return sheet


def sheet_names(sheet: Worksheet) -> list[str]:
    """The names of all sheets in the workbook that holds ``sheet``."""
    # openpyxl types parent as optional, but every sheet it loads or creates has one.
    return cast(Workbook, sheet.parent).sheetnames
