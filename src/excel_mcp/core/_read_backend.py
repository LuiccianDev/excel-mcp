"""Read-only worksheet backend abstraction with optional Rust (python-calamine) acceleration."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
import datetime
import importlib.util
from itertools import islice
import math
import os
from pathlib import Path
from typing import Any, Literal, Protocol
import zipfile

from excel_mcp.core._io import _path_locks, _validate_xlsx_archive
from excel_mcp.exceptions import SheetNotFoundError, ValidationError, WorkbookError
from excel_mcp.utils.cell_utils import get_column_letter
from excel_mcp.utils.metrics import measure_phase
from excel_mcp.utils.paths import resolve_max_file_size
from excel_mcp.utils.safe_io import open_regular_file_for_read

ReadBackendMode = Literal["auto", "calamine", "openpyxl"]


def _normalize_backend_mode() -> ReadBackendMode:
    raw = os.environ.get("EXCEL_MCP_READ_BACKEND", "auto").strip().lower()
    if raw in ("", "auto"):
        return "auto"
    if raw == "calamine":
        return "calamine"
    if raw == "openpyxl":
        return "openpyxl"
    raise ValidationError(
        f"Invalid EXCEL_MCP_READ_BACKEND value {raw!r}; expected 'auto', 'calamine', or 'openpyxl'."
    )


def is_calamine_available() -> bool:
    """Return True when the optional python-calamine Rust extension is installed."""
    return importlib.util.find_spec("python_calamine") is not None


def active_read_backend(
    *, include_formulas: bool = False
) -> Literal["calamine", "openpyxl"]:
    """Resolve the active read backend for a session without importing unused libraries."""
    if include_formulas:
        return "openpyxl"
    mode = _normalize_backend_mode()
    if mode == "openpyxl":
        return "openpyxl"
    if mode == "calamine":
        if not is_calamine_available():
            raise ValidationError(
                "EXCEL_MCP_READ_BACKEND='calamine' requested, but 'python-calamine' is not installed. "
                "Install with: pip install 'luiccian-excel-mcp[fast]'"
            )
        return "calamine"
    return "calamine" if is_calamine_available() else "openpyxl"


def _normalize_calamine_value(value: Any) -> Any:
    """Normalize calamine cell values to match openpyxl's Python types."""
    if value == "":
        return None
    if isinstance(value, float) and math.isfinite(value) and value.is_integer():
        return int(value)
    if type(value) is datetime.date:
        return datetime.datetime(value.year, value.month, value.day)
    return value


class _RowSliceSheet(Protocol):
    title: str
    max_row: int | None
    max_column: int | None

    def iter_rows(
        self,
        *,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | None = None,
        max_col: int | None = None,
        values_only: bool = True,
    ) -> Iterator[tuple[Any, ...]]: ...


class CalamineSheetAdapter:
    """Thin openpyxl-compatible read-only adapter over a python-calamine worksheet."""

    def __init__(self, sheet: Any, name: str) -> None:
        self._sheet = sheet
        self.title = name
        start = getattr(sheet, "start", None)
        end = getattr(sheet, "end", None)
        if start is None or end is None:
            self._is_empty = True
            self._start_row_0 = 0
            self._start_col_0 = 0
            self.max_row = 1
            self.max_column = 1
            self.dimensions = "A1:A1"
        else:
            self._is_empty = False
            self._start_row_0 = int(start[0])
            self._start_col_0 = int(start[1])
            self.max_row = int(end[0]) + 1
            self.max_column = int(end[1]) + 1
            self.dimensions = (
                f"{get_column_letter(self._start_col_0 + 1)}{self._start_row_0 + 1}"
                f":{get_column_letter(self.max_column)}{self.max_row}"
            )

    def iter_rows(
        self,
        *,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | None = None,
        max_col: int | None = None,
        values_only: bool = True,
    ) -> Iterator[tuple[Any, ...]]:
        """Yield 1-based aligned row tuples matching openpyxl's iter_rows contract."""
        if not values_only:
            raise NotImplementedError(
                "CalamineSheetAdapter only supports values_only=True."
            )
        if self._is_empty:
            return

        r_start = max(1, min_row or 1)
        r_end = self.max_row if max_row is None else min(max_row, self.max_row)
        c_start = max(1, min_col or 1)
        c_end = self.max_column if max_col is None else min(max_col, self.max_column)
        if r_start > r_end or c_start > c_end:
            return

        start_col_0 = self._start_col_0
        col_indices = range(c_start - 1, c_end)
        # In python-calamine 0.11+, iter_rows() starts at Excel row 1 (0-based 0)
        # while columns start at sheet.start[1].
        for raw_row in islice(self._sheet.iter_rows(), r_start - 1, r_end):
            row_len = len(raw_row)
            yield tuple(
                _normalize_calamine_value(raw_row[rel])
                if 0 <= (rel := c0 - start_col_0) < row_len
                else None
                for c0 in col_indices
            )


class CalamineWorkbookAdapter:
    """Thin openpyxl-compatible read-only adapter over CalamineWorkbook."""

    read_only = True

    def __init__(self, workbook: Any) -> None:
        self._wb = workbook
        self.sheetnames: list[str] = list(workbook.sheet_names)
        self._sheet_cache: dict[str, CalamineSheetAdapter] = {}

    @property
    def active(self) -> CalamineSheetAdapter | None:
        if not self.sheetnames:
            return None
        return self[self.sheetnames[0]]

    @property
    def worksheets(self) -> list[CalamineSheetAdapter]:
        return [self[name] for name in self.sheetnames]

    def __getitem__(self, name: str) -> CalamineSheetAdapter:
        if name not in self._sheet_cache:
            if name not in self.sheetnames:
                raise SheetNotFoundError(f"Worksheet '{name}' not found in workbook.")
            self._sheet_cache[name] = CalamineSheetAdapter(
                self._wb.get_sheet_by_name(name), name
            )
        return self._sheet_cache[name]

    def close(self) -> None:
        self._sheet_cache.clear()
        close_fn = getattr(self._wb, "close", None)
        if callable(close_fn):
            close_fn()


@contextmanager
def open_calamine_workbook(
    filename: str | Path,
    *,
    streaming_read: bool = True,
) -> Iterator[CalamineWorkbookAdapter]:
    """Open an .xlsx workbook via python-calamine under the same safety guards as workbook_session."""
    import python_calamine

    with _path_locks.acquire(Path(filename), exclusive=False):
        with open_regular_file_for_read(filename) as (stream, st, normalized_path):
            effective_limit = resolve_max_file_size()
            if st.st_size > effective_limit:
                raise ValidationError(
                    f"File '{normalized_path.name}' ({st.st_size} bytes) exceeds maximum allowed size ({effective_limit} bytes)."
                )
            stat_key = (
                str(normalized_path),
                st.st_mtime_ns,
                st.st_size,
                st.st_ino,
            )
            with measure_phase("io_validate_ms"):
                _validate_xlsx_archive(
                    stream,
                    normalized_path.name,
                    archive_size=st.st_size,
                    stat_key=stat_key,
                    streaming_read=streaming_read,
                    rust_fast_worksheet_scan=streaming_read,
                )
            stream.seek(0)
            with measure_phase("io_read_ms"):
                try:
                    raw_wb = python_calamine.CalamineWorkbook.from_filelike(stream)
                except (
                    python_calamine.CalamineError,
                    python_calamine.ZipError,
                    python_calamine.XmlError,
                    zipfile.BadZipFile,
                    OSError,
                    ValueError,
                ) as exc:
                    raise WorkbookError(
                        f"Failed to load workbook '{normalized_path.name}': {exc}"
                    ) from exc
            adapter = CalamineWorkbookAdapter(raw_wb)
            try:
                yield adapter
            finally:
                adapter.close()


@contextmanager
def open_read_workbook(
    filename: str | Path,
    *,
    include_formulas: bool = False,
    streaming_read: bool = True,
) -> Iterator[Any]:
    """Open a workbook read-only using the fastest compatible backend (calamine or openpyxl)."""
    backend = active_read_backend(include_formulas=include_formulas)
    if backend == "calamine":
        with open_calamine_workbook(filename, streaming_read=streaming_read) as wb:
            yield wb
        return

    from excel_mcp.core._io import workbook_session

    with workbook_session(
        filename,
        mode="read",
        data_only=not include_formulas,
        streaming_read=streaming_read,
    ) as wb:
        yield wb
