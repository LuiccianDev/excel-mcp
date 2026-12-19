"""Atomic and safe file I/O operations for Excel workbooks."""

from __future__ import annotations

from contextlib import ExitStack, contextmanager
import os
from pathlib import Path
import re
import uuid
import zipfile
from collections.abc import Iterator
from typing import TYPE_CHECKING, BinaryIO, Final, Literal

import openpyxl

from excel_mcp.exceptions import SheetNotFoundError, ValidationError
from excel_mcp.utils.cell_utils import parse_cell_range
from excel_mcp.utils.metrics import measure_phase
from excel_mcp.utils.paths import DEFAULT_MAX_FILE_SIZE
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


def _validate_xlsx_archive(
    source: Path | BinaryIO, archive_name: str | None = None
) -> None:
    if isinstance(source, Path):
        name = archive_name or source.name
        if not zipfile.is_zipfile(source):
            return
        zf_cm = zipfile.ZipFile(source, "r")
    else:
        name = archive_name or "workbook.xlsx"
        source.seek(0)
        if not zipfile.is_zipfile(source):
            source.seek(0)
            return
        source.seek(0)
        zf_cm = zipfile.ZipFile(source, "r")

    with zf_cm as zf:
        infos = zf.infolist()
        if len(infos) > MAX_XLSX_ENTRIES:
            raise ValidationError(
                f"Archive '{name}' has {len(infos)} entries, exceeding limit of {MAX_XLSX_ENTRIES}."
            )
        total_uncompressed = 0
        total_compressed = 0
        for info in infos:
            total_uncompressed += info.file_size
            total_compressed += info.compress_size
            if total_uncompressed > MAX_XLSX_UNCOMPRESSED_BYTES:
                raise ValidationError(
                    f"Archive '{name}' decompressed size exceeds {MAX_XLSX_UNCOMPRESSED_BYTES} bytes."
                )
            if info.file_size > _RATIO_CHECK_MIN_BYTES and (
                info.compress_size == 0
                or info.file_size / info.compress_size > MAX_XLSX_COMPRESSION_RATIO
            ):
                raise ValidationError(
                    f"Archive member '{info.filename}' in '{name}' exceeds compression ratio limit."
                )
        if total_uncompressed > _RATIO_CHECK_MIN_BYTES and (
            total_compressed == 0
            or total_uncompressed / total_compressed > MAX_XLSX_COMPRESSION_RATIO
        ):
            raise ValidationError(
                f"Archive '{name}' exceeds aggregate compression ratio limit."
            )
        _validate_worksheet_xml_bounds(zf, infos, name)

    if not isinstance(source, Path):
        source.seek(0)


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
    create_dirs: bool = False,
) -> Iterator[openpyxl.Workbook]:
    """Open or initialize an openpyxl Workbook, atomically save on clean write exit, and always close."""
    if mode not in ("read", "edit", "create", "upsert"):
        raise ValueError(f"Invalid workbook session mode: {mode!r}")

    should_save = (mode != "read") if save is None else save

    if mode == "read" and should_save:
        raise ValueError("Cannot save a workbook opened in 'read' mode.")
    if data_only and should_save:
        raise ValueError(
            "Refusing to save a workbook loaded with data_only=True; pass save=False."
        )

    effective_create_dirs = create_dirs or bool(get_guard_create_dirs())

    with ExitStack() as stack:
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
                if st.st_size > DEFAULT_MAX_FILE_SIZE:
                    raise ValidationError(
                        f"File '{normalized_path.name}' ({st.st_size} bytes) exceeds maximum allowed size ({DEFAULT_MAX_FILE_SIZE} bytes)."
                    )
                _validate_xlsx_archive(stream, normalized_path.name)
                stream.seek(0)
                with measure_phase("io_read_ms"):
                    wb = openpyxl.load_workbook(
                        stream, read_only=(mode == "read"), data_only=data_only
                    )
                if mode != "read":
                    stack.close()

        if is_new:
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
                    atomic_save(wb, target_path, create_dirs=effective_create_dirs)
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

    with open_parent_dir_fd(target_path, create_dirs=effective_create_dirs) as (
        dir_fd,
        filename,
        normalized_path,
    ):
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
                if size > max_file_size:
                    raise ValidationError(
                        f"Saved workbook ({size} bytes) exceeds maximum allowed size ({max_file_size} bytes)."
                    )
                ensure_regular_or_missing(dir_fd, filename, normalized_path)
                os.replace(temp_name, filename, src_dir_fd=dir_fd, dst_dir_fd=dir_fd)
                replaced = True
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
                size = os.fstat(temp_fp.fileno()).st_size
            if size > max_file_size:
                raise ValidationError(
                    f"Saved workbook ({size} bytes) exceeds maximum allowed size ({max_file_size} bytes)."
                )
            ensure_regular_or_missing(None, filename, normalized_path)
            os.replace(temp_path, normalized_path)
            replaced = True
            return normalized_path
        finally:
            if temp_created and not replaced:
                try:
                    temp_path.unlink()
                except OSError:
                    pass
