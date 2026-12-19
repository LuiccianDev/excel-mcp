"""Atomic and safe file I/O operations for Excel workbooks."""

from __future__ import annotations

from collections import OrderedDict
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass
import os
from pathlib import Path
import re
import threading
import uuid
import zipfile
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
_XML_SCAN_CHUNK_BYTES: Final[int] = 64 * 1024
_XML_TAG_CARRY_MAX_BYTES: Final[int] = 16 * 1024
_VALIDATION_CACHE_MAX_ENTRIES: Final[int] = 128
_MERGE_CELL_REF_RE: Final[re.Pattern[bytes]] = re.compile(
    rb"<(?:\w+:)?mergeCell\b[^<>]*\bref\s*=\s*[\"']([^\"']+)[\"']"
)
_HYPERLINK_TAG_RE: Final[re.Pattern[bytes]] = re.compile(
    rb"<(?:\w+:)?hyperlink\b([^<>]*)/?>"
)
_REF_ATTR_RE: Final[re.Pattern[bytes]] = re.compile(rb"\bref\s*=\s*[\"']([^\"']+)[\"']")

_ArchiveStatKey = tuple[str, int, int, int]
_validation_cache_lock = threading.Lock()
_validation_cache: OrderedDict[_ArchiveStatKey, None] = OrderedDict()


def _archive_stat_key(path: Path) -> _ArchiveStatKey | None:
    resolved = path.resolve()
    try:
        st = resolved.stat()
    except OSError:
        return None
    return (str(resolved), st.st_mtime_ns, st.st_size, st.st_ino)


def _is_archive_validated(key: _ArchiveStatKey) -> bool:
    with _validation_cache_lock:
        if key in _validation_cache:
            _validation_cache.move_to_end(key)
            return True
        return False


def _mark_archive_validated(key: _ArchiveStatKey) -> None:
    with _validation_cache_lock:
        _validation_cache[key] = None
        _validation_cache.move_to_end(key)
        while len(_validation_cache) > _VALIDATION_CACHE_MAX_ENTRIES:
            _validation_cache.popitem(last=False)


def _invalidate_validation_cache(path: Path) -> None:
    resolved_str = str(path.resolve())
    with _validation_cache_lock:
        stale_keys = [key for key in _validation_cache if key[0] == resolved_str]
        for key in stale_keys:
            del _validation_cache[key]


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


@dataclass
class _XmlTagCounters:
    merge_count: int = 0
    merge_area: int = 0
    hyperlink_count: int = 0
    hyperlink_area: int = 0


def _scan_xml_segment(
    segment: bytes,
    counters: _XmlTagCounters,
    member_name: str,
    archive_name: str,
    *,
    scan_hyperlinks: bool = True,
) -> None:
    if not segment:
        return
    if b"mergeCell" in segment:
        for match in _MERGE_CELL_REF_RE.finditer(segment):
            counters.merge_count += 1
            if counters.merge_count > MAX_XLSX_MERGE_CELLS:
                raise ValidationError(
                    f"Worksheet '{member_name}' in '{archive_name}' exceeds mergeCell limit ({MAX_XLSX_MERGE_CELLS})."
                )
            raw_ref = match.group(1)
            if raw_ref:
                ref_str = raw_ref.decode("ascii", errors="ignore")
                counters.merge_area += _range_area_from_ref(ref_str)
                if counters.merge_area > MAX_XLSX_MERGE_AREA:
                    raise ValidationError(
                        f"Worksheet '{member_name}' in '{archive_name}' exceeds mergeCell area limit ({MAX_XLSX_MERGE_AREA} cells)."
                    )
    if scan_hyperlinks and b"hyperlink" in segment:
        for match in _HYPERLINK_TAG_RE.finditer(segment):
            counters.hyperlink_count += 1
            if counters.hyperlink_count > MAX_XLSX_HYPERLINKS:
                raise ValidationError(
                    f"Worksheet '{member_name}' in '{archive_name}' exceeds hyperlink limit ({MAX_XLSX_HYPERLINKS})."
                )
            ref_match = _REF_ATTR_RE.search(match.group(1))
            raw_ref = ref_match.group(1) if ref_match is not None else b""
            if raw_ref:
                ref_str = raw_ref.decode("ascii", errors="ignore")
                counters.hyperlink_area += _range_area_from_ref(ref_str)
                if counters.hyperlink_area > MAX_XLSX_HYPERLINK_AREA:
                    raise ValidationError(
                        f"Worksheet '{member_name}' in '{archive_name}' exceeds hyperlink area limit ({MAX_XLSX_HYPERLINK_AREA} cells)."
                    )


def _check_streamed_byte_bounds(
    member_bytes: int,
    archive_bytes: int,
    max_member_bytes: int,
    effective_member_compressed: int,
    effective_archive_compressed: int,
    member_name: str,
    archive_name: str,
) -> None:
    if member_bytes > max_member_bytes:
        raise ValidationError(
            f"Archive member '{member_name}' in '{archive_name}' exceeds decompressed byte limit ({max_member_bytes} bytes)."
        )
    if archive_bytes > MAX_XLSX_UNCOMPRESSED_BYTES:
        raise ValidationError(
            f"Archive '{archive_name}' decompressed size exceeds {MAX_XLSX_UNCOMPRESSED_BYTES} bytes."
        )
    if member_bytes > _RATIO_CHECK_MIN_BYTES and (
        effective_member_compressed <= 0
        or member_bytes / effective_member_compressed > MAX_XLSX_COMPRESSION_RATIO
    ):
        raise ValidationError(
            f"Archive member '{member_name}' in '{archive_name}' exceeds compression ratio limit."
        )
    if archive_bytes > _RATIO_CHECK_MIN_BYTES and (
        effective_archive_compressed <= 0
        or archive_bytes / effective_archive_compressed > MAX_XLSX_COMPRESSION_RATIO
    ):
        raise ValidationError(
            f"Archive '{archive_name}' exceeds aggregate compression ratio limit."
        )


def _stream_zip_member(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    max_member_bytes: int,
    archive_bytes: int,
    effective_archive_compressed: int,
    archive_file_size: int,
    archive_name: str,
    *,
    scan_tags: bool,
) -> int:
    member_bytes = 0
    effective_member_compressed = min(info.compress_size, archive_file_size)
    counters = _XmlTagCounters() if scan_tags else None
    carry = b""

    with zf.open(info, "r") as member:
        while True:
            chunk = member.read(_XML_SCAN_CHUNK_BYTES)
            if not chunk:
                break
            chunk_len = len(chunk)
            member_bytes += chunk_len
            archive_bytes += chunk_len
            _check_streamed_byte_bounds(
                member_bytes,
                archive_bytes,
                max_member_bytes,
                effective_member_compressed,
                effective_archive_compressed,
                info.filename,
                archive_name,
            )
            if counters is None:
                continue

            buf = carry + chunk if carry else chunk
            last_lt = buf.rfind(b"<")
            if last_lt == -1:
                carry = b""
                continue
            if buf.find(b">", last_lt) != -1:
                _scan_xml_segment(buf, counters, info.filename, archive_name)
                carry = b""
                continue

            if last_lt > 0:
                _scan_xml_segment(buf[:last_lt], counters, info.filename, archive_name)
            tail = buf[last_lt:]
            if len(tail) > _XML_TAG_CARRY_MAX_BYTES:
                _scan_xml_segment(
                    tail,
                    counters,
                    info.filename,
                    archive_name,
                    scan_hyperlinks=False,
                )
                carry = b""
            else:
                carry = tail

    if counters is not None and carry:
        _scan_xml_segment(carry, counters, info.filename, archive_name)

    return archive_bytes


_METADATA_XML_MEMBERS = frozenset(
    {
        "xl/sharedstrings.xml",
        "xl/styles.xml",
        "xl/calcchain.xml",
        "xl/workbook.xml",
    }
)


def _validate_worksheet_xml_bounds(
    zf: zipfile.ZipFile,
    infos: list[zipfile.ZipInfo],
    archive_name: str,
    *,
    archive_file_size: int,
    total_compressed: int,
) -> None:
    effective_archive_compressed = min(total_compressed, archive_file_size)
    archive_bytes = sum(
        info.file_size
        for info in infos
        if not info.filename.lstrip("/").lower().endswith(".xml")
    )
    for info in infos:
        lower_name = info.filename.lstrip("/").lower()
        if not lower_name.endswith(".xml"):
            continue
        is_metadata = lower_name in _METADATA_XML_MEMBERS
        archive_bytes = _stream_zip_member(
            zf,
            info,
            MAX_XLSX_UNCOMPRESSED_BYTES if is_metadata else MAX_WORKSHEET_XML_BYTES,
            archive_bytes,
            effective_archive_compressed,
            archive_file_size,
            archive_name,
            scan_tags=not is_metadata,
        )


def _validate_xlsx_archive(path: Path) -> None:
    cache_key = _archive_stat_key(path)
    if cache_key is not None and _is_archive_validated(cache_key):
        return
    if not zipfile.is_zipfile(path):
        return
    archive_file_size = cache_key[2] if cache_key is not None else path.stat().st_size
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
        _validate_worksheet_xml_bounds(
            zf,
            infos,
            path.name,
            archive_file_size=archive_file_size,
            total_compressed=total_compressed,
        )
    if cache_key is not None and _archive_stat_key(path) == cache_key:
        _mark_archive_validated(cache_key)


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

    is_new = mode == "create" or (mode == "upsert" and not path.exists())
    if mode == "read" or mode == "edit" or (mode == "upsert" and not is_new):
        if not path.exists():
            raise FileNotFoundError(f"Workbook not found: {path}")
        with measure_phase("io_validate_ms"):
            _validate_xlsx_archive(path)
        with measure_phase("io_read_ms"):
            wb = openpyxl.load_workbook(
                str(path), read_only=(mode == "read"), data_only=data_only
            )
    elif is_new:
        if initial_sheet is not None:
            _validate_new_sheet_name(initial_sheet)
        wb = openpyxl.Workbook()
    else:
        raise ValueError(f"Invalid workbook session mode: {mode!r}")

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
    parent_dir.mkdir(parents=True, exist_ok=True)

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
        _invalidate_validation_cache(dest)
        return dest
    finally:
        if temp_path.exists():
            try:
                temp_path.unlink()
            except OSError:
                pass
