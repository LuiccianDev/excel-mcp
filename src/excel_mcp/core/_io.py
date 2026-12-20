"""Atomic and safe file I/O operations for Excel workbooks."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import ExitStack, contextmanager
import os
from pathlib import Path
import uuid
import xml.etree.ElementTree as ET
import zipfile
import zlib
from typing import TYPE_CHECKING, Literal

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException

from excel_mcp.core._io_archive import (
    MAX_WORKSHEET_XML_BYTES as MAX_WORKSHEET_XML_BYTES,
    MAX_XLSX_CELLS as MAX_XLSX_CELLS,
    MAX_XLSX_COMPRESSION_RATIO as MAX_XLSX_COMPRESSION_RATIO,
    MAX_XLSX_CONDITIONAL_FORMATTINGS as MAX_XLSX_CONDITIONAL_FORMATTINGS,
    MAX_XLSX_DATA_VALIDATIONS as MAX_XLSX_DATA_VALIDATIONS,
    MAX_XLSX_DEFINED_NAMES as MAX_XLSX_DEFINED_NAMES,
    MAX_XLSX_ENTRIES as MAX_XLSX_ENTRIES,
    MAX_XLSX_HYPERLINK_AREA as MAX_XLSX_HYPERLINK_AREA,
    MAX_XLSX_HYPERLINKS as MAX_XLSX_HYPERLINKS,
    MAX_XLSX_MERGE_AREA as MAX_XLSX_MERGE_AREA,
    MAX_XLSX_MERGE_CELLS as MAX_XLSX_MERGE_CELLS,
    MAX_XLSX_ROWS as MAX_XLSX_ROWS,
    MAX_XLSX_SHARED_STRINGS as MAX_XLSX_SHARED_STRINGS,
    MAX_XLSX_STYLE_ELEMENTS as MAX_XLSX_STYLE_ELEMENTS,
    MAX_XLSX_UNCOMPRESSED_BYTES as MAX_XLSX_UNCOMPRESSED_BYTES,
    MAX_XLSX_XML_DEPTH as MAX_XLSX_XML_DEPTH,
    _ArchiveStatKey as _ArchiveStatKey,
    _METADATA_XML_MEMBERS as _METADATA_XML_MEMBERS,
    _OLE2_MAGIC as _OLE2_MAGIC,
    _RATIO_CHECK_MIN_BYTES as _RATIO_CHECK_MIN_BYTES,
    _REQUIRED_OOXML_ENTRIES as _REQUIRED_OOXML_ENTRIES,
    _REQUIRED_OOXML_PARTS as _REQUIRED_OOXML_PARTS,
    _VALIDATION_CACHE_MAX_ENTRIES as _VALIDATION_CACHE_MAX_ENTRIES,
    _ZIP_READ_CHUNK_SIZE as _ZIP_READ_CHUNK_SIZE,
    _XmlBoundsHandler as _XmlBoundsHandler,
    _archive_stat_key as _archive_stat_key,
    _ensure_defusedxml_enabled,
    _invalidate_validation_cache,
    _is_archive_validated as _is_archive_validated,
    _is_xml_member as _is_xml_member,
    _local_tag_name as _local_tag_name,
    _mark_archive_validated as _mark_archive_validated,
    _member_byte_limit as _member_byte_limit,
    _range_area_from_ref as _range_area_from_ref,
    _stream_validate_xml_member as _stream_validate_xml_member,
    _stream_validate_zip_sizes as _stream_validate_zip_sizes,
    _validate_xlsx_archive,
    _validation_cache as _validation_cache,
    _validation_cache_lock as _validation_cache_lock,
    _verify_saved_xlsx_archive,
)
from excel_mcp.core._io_locks import (
    DEFAULT_LOCK_TIMEOUT_SECONDS as DEFAULT_LOCK_TIMEOUT_SECONDS,
    DEFAULT_STALE_TMP_AGE_SECONDS as DEFAULT_STALE_TMP_AGE_SECONDS,
    _LockEntry as _LockEntry,
    _PathLockRegistry as _PathLockRegistry,
    _ReentrantRWLock as _ReentrantRWLock,
    _canonical_lock_key as _canonical_lock_key,
    _cleanup_stale_temp_files,
    _get_lock_timeout_seconds as _get_lock_timeout_seconds,
    _path_locks,
)
from excel_mcp.core.ooxml_formulas import (
    apply_dynamic_array_metadata,
    extract_existing_metadata_xml,
)
from excel_mcp.exceptions import SheetNotFoundError, ValidationError, WorkbookError
from excel_mcp.utils.metrics import measure_phase
from excel_mcp.utils.paths import resolve_max_file_size
from excel_mcp.utils.safe_io import (
    ensure_regular_or_missing,
    get_guard_create_dirs,
    open_parent_dir_fd,
    open_regular_file_for_read,
)

if TYPE_CHECKING:
    from openpyxl.worksheet.worksheet import Worksheet

SessionMode = Literal["read", "edit", "create", "upsert"]
_INVALID_SHEET_CHARS = frozenset(r"[]:*?/\\")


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
    if name.endswith("'"):
        raise ValidationError("Sheet name cannot end with a single quote.")
    if name.lower() == "history":
        raise ValidationError(
            f"Sheet name '{name}' is reserved by Excel and cannot be used."
        )


_validate_new_sheet_name = validate_sheet_name


@contextmanager
def workbook_session(
    filename: str | Path,
    *,
    mode: SessionMode = "edit",
    data_only: bool = False,
    initial_sheet: str | None = "Sheet1",
    save: bool | None = None,
    create_dirs: bool = False,
    write_only: bool = False,
    streaming_read: bool = False,
) -> Iterator[openpyxl.Workbook]:
    """Open or initialize an openpyxl Workbook, atomically save on clean write exit, and always close."""
    if mode not in ("read", "edit", "create", "upsert"):
        raise ValueError(f"Invalid workbook session mode: {mode!r}")

    should_save = (mode != "read") if save is None else save

    if mode == "read" and should_save:
        raise ValueError("Cannot save a workbook opened in 'read' mode.")
    if streaming_read and mode != "read":
        raise ValueError("streaming_read=True is only supported with mode='read'.")
    if data_only and should_save:
        raise ValueError(
            "Refusing to save a workbook loaded with data_only=True; pass save=False."
        )
    if write_only and mode != "create":
        raise ValueError("write_only=True is only supported with mode='create'.")
    effective_create_dirs = create_dirs or bool(get_guard_create_dirs())
    exclusive = mode != "read"

    with _path_locks.acquire(Path(filename), exclusive=exclusive), ExitStack() as stack:
        is_new = mode == "create"
        target_path: str | Path = filename
        wb: openpyxl.Workbook

        if mode in ("read", "edit", "upsert"):
            try:
                stream, st, normalized_path = stack.enter_context(
                    open_regular_file_for_read(filename)
                )
            except FileNotFoundError:
                if mode == "upsert":
                    is_new = True
                else:
                    raise
            else:
                target_path = normalized_path
                effective_limit = resolve_max_file_size()
                if st.st_size > effective_limit:
                    raise ValidationError(
                        f"File '{normalized_path.name}' ({st.st_size} bytes) exceeds maximum allowed size ({effective_limit} bytes)."
                    )
                _ensure_defusedxml_enabled()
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
                    )
                existing_metadata_xml = (
                    extract_existing_metadata_xml(normalized_path)
                    if mode != "read"
                    else None
                )
                stream.seek(0)
                with measure_phase("io_read_ms"):
                    try:
                        wb = openpyxl.load_workbook(
                            stream, read_only=(mode == "read"), data_only=data_only
                        )
                    except (
                        zipfile.BadZipFile,
                        KeyError,
                        ET.ParseError,
                        EOFError,
                        InvalidFileException,
                        zlib.error,
                    ) as exc:
                        raise WorkbookError(
                            f"Failed to load workbook '{normalized_path.name}': {exc}"
                        ) from exc
                if existing_metadata_xml is not None:
                    wb._excel_mcp_existing_metadata_xml = existing_metadata_xml
                if mode != "read":
                    stack.close()

        if is_new:
            if initial_sheet is not None:
                _validate_new_sheet_name(initial_sheet)
            wb = openpyxl.Workbook(write_only=write_only)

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
                    atomic_save(wb, target_path, create_dirs=effective_create_dirs)
        except (
            zipfile.BadZipFile,
            ET.ParseError,
            EOFError,
            InvalidFileException,
            zlib.error,
        ) as exc:
            raise WorkbookError(
                f"Failed to read workbook '{Path(target_path).name}': {exc}"
            ) from exc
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
    max_file_size: int | None = None,
    create_dirs: bool = False,
) -> Path:
    """Save an openpyxl Workbook to target_path atomically.

    Writes to a temporary file in the same directory (guaranteeing the same filesystem)
    anchored via ``dir_fd`` with ``O_NOFOLLOW`` on POSIX, and renames it via
    ``os.replace`` to prevent partial writes and symlink TOCTOU escapes.

    Args:
        wb: The openpyxl Workbook object to serialize.
        target_path: Destination path for the .xlsx file.
        max_file_size: Maximum allowed serialized file size in bytes.
        create_dirs: Whether missing parent directories may be created.

    Returns:
        Path: Normalized destination Path.
    """
    effective_create_dirs = create_dirs or bool(get_guard_create_dirs())
    effective_limit = (
        resolve_max_file_size() if max_file_size is None else max_file_size
    )

    with (
        _path_locks.acquire(Path(target_path), exclusive=True),
        open_parent_dir_fd(target_path, create_dirs=effective_create_dirs) as (
            dir_fd,
            filename,
            normalized_path,
        ),
    ):
        _cleanup_stale_temp_files(normalized_path.parent)
        ensure_regular_or_missing(dir_fd, filename, normalized_path)
        temp_name = f".tmp_{uuid.uuid4().hex}_{filename}"
        temp_created = False
        replaced = False

        if dir_fd is not None:
            temp_flags = (
                os.O_WRONLY
                | os.O_CREAT
                | os.O_EXCL
                | getattr(os, "O_NOFOLLOW", 0)
                | getattr(os, "O_CLOEXEC", 0)
            )
            try:
                temp_fd = os.open(temp_name, temp_flags, 0o600, dir_fd=dir_fd)
                temp_created = True
                with os.fdopen(temp_fd, "wb") as temp_fp:
                    wb.save(temp_fp)
                    temp_fp.flush()
                    size = os.fstat(temp_fp.fileno()).st_size
                if size > effective_limit:
                    raise ValidationError(
                        f"Saved workbook ({size} bytes) exceeds maximum allowed size ({effective_limit} bytes)."
                    )
                verify_fd = os.open(
                    temp_name,
                    os.O_RDONLY
                    | getattr(os, "O_NOFOLLOW", 0)
                    | getattr(os, "O_CLOEXEC", 0),
                    dir_fd=dir_fd,
                )
                with os.fdopen(verify_fd, "rb") as verify_fp:
                    _verify_saved_xlsx_archive(verify_fp, normalized_path.name)
                existing_metadata_xml: bytes | None = getattr(
                    wb, "_excel_mcp_existing_metadata_xml", None
                )
                if apply_dynamic_array_metadata(
                    normalized_path.parent / temp_name,
                    existing_metadata_xml=existing_metadata_xml,
                ):
                    verify_fd = os.open(
                        temp_name,
                        os.O_RDONLY
                        | getattr(os, "O_NOFOLLOW", 0)
                        | getattr(os, "O_CLOEXEC", 0),
                        dir_fd=dir_fd,
                    )
                    with os.fdopen(verify_fd, "rb") as verify_fp:
                        size = os.fstat(verify_fp.fileno()).st_size
                        if size > effective_limit:
                            raise ValidationError(
                                f"Saved workbook ({size} bytes) exceeds maximum allowed size ({effective_limit} bytes)."
                            )
                        _verify_saved_xlsx_archive(verify_fp, normalized_path.name)
                ensure_regular_or_missing(dir_fd, filename, normalized_path)
                os.replace(temp_name, filename, src_dir_fd=dir_fd, dst_dir_fd=dir_fd)
                replaced = True
                _invalidate_validation_cache(normalized_path)
                return normalized_path
            finally:
                if temp_created and not replaced:
                    try:
                        os.unlink(temp_name, dir_fd=dir_fd)
                    except OSError:
                        pass

        temp_path = normalized_path.parent / temp_name
        try:
            temp_fd = os.open(temp_path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            temp_created = True
            with os.fdopen(temp_fd, "wb") as temp_fp:
                wb.save(temp_fp)
                temp_fp.flush()
            size = temp_path.stat().st_size
            if size > effective_limit:
                raise ValidationError(
                    f"Saved workbook ({size} bytes) exceeds maximum allowed size ({effective_limit} bytes)."
                )
            _verify_saved_xlsx_archive(temp_path, normalized_path.name)
            saved_metadata_xml: bytes | None = getattr(
                wb, "_excel_mcp_existing_metadata_xml", None
            )
            if apply_dynamic_array_metadata(
                temp_path, existing_metadata_xml=saved_metadata_xml
            ):
                size = temp_path.stat().st_size
                if size > effective_limit:
                    raise ValidationError(
                        f"Saved workbook ({size} bytes) exceeds maximum allowed size ({effective_limit} bytes)."
                    )
                _verify_saved_xlsx_archive(temp_path, normalized_path.name)
            ensure_regular_or_missing(None, filename, normalized_path)
            os.replace(temp_path, normalized_path)
            replaced = True
            _invalidate_validation_cache(normalized_path)
            return normalized_path
        finally:
            if temp_created and not replaced:
                try:
                    temp_path.unlink()
                except OSError:
                    pass
