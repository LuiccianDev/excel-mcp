"""Atomic and safe file I/O operations for Excel workbooks."""

from __future__ import annotations

from contextlib import contextmanager
import logging
import math
import os
from pathlib import Path
import re
import threading
import time
import uuid
import zipfile
from collections.abc import Iterator
from typing import TYPE_CHECKING, Final, Literal

import openpyxl

from excel_mcp.exceptions import SheetNotFoundError, ValidationError
from excel_mcp.utils.cell_utils import parse_cell_range
from excel_mcp.utils.metrics import measure_phase
from excel_mcp.utils.paths import DEFAULT_MAX_FILE_SIZE

if TYPE_CHECKING:
    from openpyxl.worksheet.worksheet import Worksheet

SessionMode = Literal["read", "edit", "create", "upsert"]
_INVALID_SHEET_CHARS = frozenset(r"[]:*?/\\")
MAX_XLSX_ENTRIES: Final[int] = 10_000
MAX_XLSX_UNCOMPRESSED_BYTES: Final[int] = 250 * 1024 * 1024
MAX_XLSX_COMPRESSION_RATIO: Final[float] = 100.0
_RATIO_CHECK_MIN_BYTES: Final[int] = 1024 * 1024
MAX_XLSX_MERGE_CELLS: Final[int] = 10_000
MAX_XLSX_MERGE_AREA: Final[int] = 100_000
MAX_XLSX_HYPERLINKS: Final[int] = 10_000
MAX_XLSX_HYPERLINK_AREA: Final[int] = 100_000
MAX_WORKSHEET_XML_BYTES: Final[int] = 50 * 1024 * 1024
_MERGE_CELL_REF_RE: Final[re.Pattern[bytes]] = re.compile(
    rb"<(?:\w+:)?mergeCell\b[^<>]*\bref\s*=\s*[\"']([^\"']+)[\"']"
)
_HYPERLINK_TAG_RE: Final[re.Pattern[bytes]] = re.compile(
    rb"<(?:\w+:)?hyperlink\b([^<>]*)/?>"
)
_REF_ATTR_RE: Final[re.Pattern[bytes]] = re.compile(rb"\bref\s*=\s*[\"']([^\"']+)[\"']")
DEFAULT_LOCK_TIMEOUT_SECONDS: Final[float] = 30.0
DEFAULT_STALE_TMP_AGE_SECONDS: Final[float] = 3600.0

logger = logging.getLogger(__name__)


def _canonical_lock_key(path: str | Path) -> str:
    """Return a canonical, case-normalized path key for per-file locking."""
    return os.path.normcase(os.path.realpath(os.fspath(path)))


def _get_lock_timeout_seconds() -> float:
    """Return configured lock acquisition timeout from EXCEL_MCP_LOCK_TIMEOUT_SECONDS."""
    raw = os.environ.get("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "").strip()
    if not raw:
        return DEFAULT_LOCK_TIMEOUT_SECONDS
    try:
        value = float(raw)
    except ValueError:
        logger.warning(
            "Invalid EXCEL_MCP_LOCK_TIMEOUT_SECONDS=%r; falling back to %.1fs.",
            raw,
            DEFAULT_LOCK_TIMEOUT_SECONDS,
        )
        return DEFAULT_LOCK_TIMEOUT_SECONDS
    if not math.isfinite(value) or value < 0:
        logger.warning(
            "Non-finite or negative EXCEL_MCP_LOCK_TIMEOUT_SECONDS=%r; falling back to %.1fs.",
            raw,
            DEFAULT_LOCK_TIMEOUT_SECONDS,
        )
        return DEFAULT_LOCK_TIMEOUT_SECONDS
    return value


class _ReentrantRWLock:
    """Writer-preferring reentrant reader-writer lock using standard library primitives."""

    def __init__(self) -> None:
        self._cond = threading.Condition(threading.Lock())
        self._readers: dict[int, int] = {}
        self._writer: int | None = None
        self._write_count: int = 0
        self._waiting_writers: int = 0

    def acquire_read(self, timeout: float | None = None) -> bool:
        tid = threading.get_ident()
        deadline = None if timeout is None else time.monotonic() + timeout
        with self._cond:
            if self._writer == tid or tid in self._readers:
                self._readers[tid] = self._readers.get(tid, 0) + 1
                return True
            while self._writer is not None or self._waiting_writers > 0:
                if deadline is not None:
                    remaining = deadline - time.monotonic()
                    if remaining <= 0:
                        return False
                    self._cond.wait(remaining)
                else:
                    self._cond.wait()
            self._readers[tid] = 1
            return True

    def release_read(self) -> None:
        tid = threading.get_ident()
        with self._cond:
            count = self._readers.get(tid, 0)
            if count <= 0:
                raise RuntimeError("Cannot release unowned read lock.")
            if count == 1:
                del self._readers[tid]
                if not self._readers:
                    self._cond.notify_all()
            else:
                self._readers[tid] = count - 1

    def acquire_write(self, timeout: float | None = None) -> bool:
        tid = threading.get_ident()
        deadline = None if timeout is None else time.monotonic() + timeout
        with self._cond:
            if self._writer == tid:
                self._write_count += 1
                return True
            self._waiting_writers += 1
            try:
                while (
                    self._writer is not None
                    or (len(self._readers) - (1 if tid in self._readers else 0)) > 0
                ):
                    if deadline is not None:
                        remaining = deadline - time.monotonic()
                        if remaining <= 0:
                            return False
                        self._cond.wait(remaining)
                    else:
                        self._cond.wait()
                self._writer = tid
                self._write_count = 1
                return True
            finally:
                self._waiting_writers -= 1
                if self._writer is None and self._waiting_writers == 0:
                    self._cond.notify_all()

    def release_write(self) -> None:
        tid = threading.get_ident()
        with self._cond:
            if self._writer != tid or self._write_count <= 0:
                raise RuntimeError("Cannot release unowned write lock.")
            self._write_count -= 1
            if self._write_count == 0:
                self._writer = None
                self._cond.notify_all()


class _LockEntry:
    """Reference-counted lock entry stored in _PathLockRegistry."""

    __slots__ = ("lock", "refcount")

    def __init__(self) -> None:
        self.lock = _ReentrantRWLock()
        self.refcount = 0


class _PathLockRegistry:
    """Thread-safe registry of reference-counted per-path reader-writer locks."""

    def __init__(self) -> None:
        self._guard = threading.Lock()
        self._entries: dict[str, _LockEntry] = {}

    @contextmanager
    def acquire(
        self,
        path: str | Path,
        *,
        exclusive: bool,
        timeout: float | None = None,
    ) -> Iterator[None]:
        key = _canonical_lock_key(path)
        eff_timeout = _get_lock_timeout_seconds() if timeout is None else timeout
        with self._guard:
            entry = self._entries.get(key)
            if entry is None:
                entry = _LockEntry()
                self._entries[key] = entry
            entry.refcount += 1

        acquired = False
        try:
            if exclusive:
                acquired = entry.lock.acquire_write(timeout=eff_timeout)
            else:
                acquired = entry.lock.acquire_read(timeout=eff_timeout)
            if not acquired:
                mode_label = "exclusive" if exclusive else "shared"
                raise TimeoutError(
                    f"Timed out after {eff_timeout:g}s waiting for {mode_label} lock on workbook '{path}'."
                )
            yield
        finally:
            if acquired:
                if exclusive:
                    entry.lock.release_write()
                else:
                    entry.lock.release_read()
            with self._guard:
                entry.refcount -= 1
                if entry.refcount == 0 and self._entries.get(key) is entry:
                    del self._entries[key]


_path_locks = _PathLockRegistry()


def _cleanup_stale_temp_files(
    parent_dir: Path,
    *,
    max_age_seconds: float = DEFAULT_STALE_TMP_AGE_SECONDS,
) -> int:
    """Remove orphaned .tmp_* files older than max_age_seconds in parent_dir."""
    removed = 0
    cutoff = time.time() - max_age_seconds
    try:
        with os.scandir(parent_dir) as entries:
            for entry in entries:
                if not entry.name.startswith(".tmp_"):
                    continue
                try:
                    if not entry.is_file(follow_symlinks=False):
                        continue
                    if entry.stat(follow_symlinks=False).st_mtime < cutoff:
                        os.unlink(entry.path)
                        removed += 1
                except OSError:
                    pass
    except OSError:
        pass
    return removed


def _range_area_from_ref(ref_str: str) -> int:
    cleaned = ref_str.replace("$", "").strip()
    if not cleaned:
        return 0
    if ":" in cleaned:
        start_part, end_part = cleaned.split(":", 1)
        try:
            start_row, start_col, _, _ = parse_cell_range(start_part)
            end_row, end_col, _, _ = parse_cell_range(end_part)
        except ValueError:
            return 0
        return (abs(end_row - start_row) + 1) * (abs(end_col - start_col) + 1)
    try:
        parse_cell_range(cleaned)
    except ValueError:
        return 0
    return 1


def _check_xml_tag_bounds(
    data: bytes,
    tag_pattern: re.Pattern[bytes],
    max_count: int,
    max_area: int,
    label: str,
    member_name: str,
    archive_name: str,
    *,
    extract_attr_ref: bool = False,
) -> None:
    count = 0
    total_area = 0
    for match in tag_pattern.finditer(data):
        count += 1
        if count > max_count:
            raise ValidationError(
                f"Worksheet '{member_name}' in '{archive_name}' exceeds {label} limit ({max_count})."
            )
        if extract_attr_ref:
            ref_match = _REF_ATTR_RE.search(match.group(1))
            raw_ref = ref_match.group(1) if ref_match is not None else b""
        else:
            raw_ref = match.group(1)
        if raw_ref:
            ref_str = raw_ref.decode("ascii", errors="ignore")
            total_area += _range_area_from_ref(ref_str)
            if total_area > max_area:
                raise ValidationError(
                    f"Worksheet '{member_name}' in '{archive_name}' exceeds {label} area limit ({max_area} cells)."
                )


def _read_bounded_zip_member(
    zf: zipfile.ZipFile, info: zipfile.ZipInfo, max_bytes: int, archive_name: str
) -> bytes:
    with zf.open(info, "r") as member:
        data = member.read(max_bytes + 1)
    if len(data) > max_bytes:
        raise ValidationError(
            f"Archive member '{info.filename}' in '{archive_name}' exceeds decompressed byte limit ({max_bytes} bytes)."
        )
    return data


_METADATA_XML_MEMBERS = frozenset(
    {
        "xl/sharedstrings.xml",
        "xl/styles.xml",
        "xl/calcchain.xml",
        "xl/workbook.xml",
    }
)


def _validate_worksheet_xml_bounds(
    zf: zipfile.ZipFile, infos: list[zipfile.ZipInfo], archive_name: str
) -> None:
    for info in infos:
        lower_name = info.filename.lstrip("/").lower()
        if not lower_name.endswith(".xml"):
            continue
        if lower_name in _METADATA_XML_MEMBERS:
            _read_bounded_zip_member(
                zf, info, MAX_XLSX_UNCOMPRESSED_BYTES, archive_name
            )
            continue
        data = _read_bounded_zip_member(zf, info, MAX_WORKSHEET_XML_BYTES, archive_name)
        _check_xml_tag_bounds(
            data,
            _MERGE_CELL_REF_RE,
            MAX_XLSX_MERGE_CELLS,
            MAX_XLSX_MERGE_AREA,
            "mergeCell",
            info.filename,
            archive_name,
        )
        _check_xml_tag_bounds(
            data,
            _HYPERLINK_TAG_RE,
            MAX_XLSX_HYPERLINKS,
            MAX_XLSX_HYPERLINK_AREA,
            "hyperlink",
            info.filename,
            archive_name,
            extract_attr_ref=True,
        )


def _validate_xlsx_archive(path: Path) -> None:
    if not zipfile.is_zipfile(path):
        return
    with zipfile.ZipFile(path, "r") as zf:
        infos = zf.infolist()
        if len(infos) > MAX_XLSX_ENTRIES:
            raise ValidationError(
                f"Archive '{path.name}' has {len(infos)} entries, exceeding limit of {MAX_XLSX_ENTRIES}."
            )
        total_uncompressed = 0
        total_compressed = 0
        for info in infos:
            total_uncompressed += info.file_size
            total_compressed += info.compress_size
            if total_uncompressed > MAX_XLSX_UNCOMPRESSED_BYTES:
                raise ValidationError(
                    f"Archive '{path.name}' decompressed size exceeds {MAX_XLSX_UNCOMPRESSED_BYTES} bytes."
                )
            if info.file_size > _RATIO_CHECK_MIN_BYTES and (
                info.compress_size == 0
                or info.file_size / info.compress_size > MAX_XLSX_COMPRESSION_RATIO
            ):
                raise ValidationError(
                    f"Archive member '{info.filename}' in '{path.name}' exceeds compression ratio limit."
                )
        if total_uncompressed > _RATIO_CHECK_MIN_BYTES and (
            total_compressed == 0
            or total_uncompressed / total_compressed > MAX_XLSX_COMPRESSION_RATIO
        ):
            raise ValidationError(
                f"Archive '{path.name}' exceeds aggregate compression ratio limit."
            )
        _validate_worksheet_xml_bounds(zf, infos, path.name)


def validate_sheet_name(name: str) -> None:
    """Validate an Excel worksheet name against length, empty, and character rules."""
    if not isinstance(name, str) or not name.strip():
        raise ValidationError("Sheet name must be a non-empty string.")
    if len(name) > 31:
        raise ValidationError(
            f"Sheet name '{name}' exceeds Excel's 31-character limit."
        )
    if any(ch in _INVALID_SHEET_CHARS for ch in name):
        raise ValidationError(f"Sheet name '{name}' contains invalid Excel characters.")
    if name.startswith("'"):
        raise ValidationError("Sheet name cannot start with a single quote.")


_validate_new_sheet_name = validate_sheet_name


@contextmanager
def workbook_session(
    filename: str | Path,
    *,
    mode: SessionMode = "edit",
    data_only: bool = False,
    initial_sheet: str | None = "Sheet1",
    save: bool | None = None,
) -> Iterator[openpyxl.Workbook]:
    """Open or initialize an openpyxl Workbook, atomically save on clean write exit, and always close."""
    path = Path(filename).resolve()
    should_save = (mode != "read") if save is None else save

    if mode == "read" and should_save:
        raise ValueError("Cannot save a workbook opened in 'read' mode.")
    if data_only and should_save:
        raise ValueError(
            "Refusing to save a workbook loaded with data_only=True; pass save=False."
        )
    if mode not in ("read", "edit", "create", "upsert"):
        raise ValueError(f"Invalid workbook session mode: {mode!r}")

    exclusive = mode != "read"
    with _path_locks.acquire(path, exclusive=exclusive):
        is_new = mode == "create" or (mode == "upsert" and not path.exists())
        if mode == "read" or mode == "edit" or (mode == "upsert" and not is_new):
            if not path.exists():
                raise FileNotFoundError(f"Workbook not found: {path}")
            _validate_xlsx_archive(path)
            with measure_phase("io_read_ms"):
                wb = openpyxl.load_workbook(
                    str(path), read_only=(mode == "read"), data_only=data_only
                )
        else:
            if initial_sheet is not None:
                _validate_new_sheet_name(initial_sheet)
            wb = openpyxl.Workbook()

        try:
            if is_new and initial_sheet is not None:
                active = wb.active
                if active is not None:
                    active.title = initial_sheet
                else:
                    wb.create_sheet(initial_sheet)
            yield wb
            if should_save:
                with measure_phase("io_save_ms"):
                    atomic_save(wb, path)
        finally:
            wb.close()
            for sheet in getattr(wb, "_sheets", ()):
                cells = getattr(sheet, "_cells", None)
                if isinstance(cells, dict):
                    cells.clear()


def resolve_sheet(
    wb: openpyxl.Workbook,
    sheet_name: str | None = None,
    *,
    create_if_missing: bool = False,
) -> Worksheet:
    """Resolve sheet_name (or active sheet), optionally creating it, or raise SheetNotFoundError."""
    if sheet_name:
        if sheet_name in wb.sheetnames:
            return wb[sheet_name]
        if create_if_missing:
            if getattr(wb, "read_only", False):
                raise ValueError("Cannot create a worksheet on a read-only workbook.")
            _validate_new_sheet_name(sheet_name)
            return wb.create_sheet(sheet_name)
        raise SheetNotFoundError(f"Worksheet '{sheet_name}' not found in workbook.")
    if create_if_missing and sheet_name == "":
        raise ValidationError("Sheet name cannot be empty.")
    if wb.active is None:
        raise SheetNotFoundError("Workbook has no active worksheet.")
    return wb.active


def atomic_save(
    wb: openpyxl.Workbook,
    target_path: str | Path,
    *,
    max_file_size: int = DEFAULT_MAX_FILE_SIZE,
) -> Path:
    """Save an openpyxl Workbook to target_path atomically.

    Writes to a temporary file in the same directory (guaranteeing the same filesystem)
    and then renames it via os.replace to prevent partial or corrupted writes if an
    interruption, process kill, or crash occurs during serialization.

    Args:
        wb: The openpyxl Workbook object to serialize.
        target_path: Destination path for the .xlsx file.
        max_file_size: Maximum allowed serialized file size in bytes.

    Returns:
        Path: Resolved destination Path.
    """
    dest = Path(target_path).resolve()
    parent_dir = dest.parent

    with _path_locks.acquire(dest, exclusive=True):
        parent_dir.mkdir(parents=True, exist_ok=True)
        _cleanup_stale_temp_files(parent_dir)

        # Use hidden temp file in the same parent directory for atomic same-device rename
        temp_name = f".tmp_{uuid.uuid4().hex}_{dest.name}"
        temp_path = parent_dir / temp_name

        try:
            wb.save(str(temp_path))
            size = temp_path.stat().st_size
            if size > max_file_size:
                raise ValidationError(
                    f"Saved workbook ({size} bytes) exceeds maximum allowed size ({max_file_size} bytes)."
                )
            os.replace(temp_path, dest)
            return dest
        finally:
            if temp_path.exists():
                try:
                    temp_path.unlink()
                except OSError:
                    pass
