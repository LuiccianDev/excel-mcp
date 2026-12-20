"""Atomic and safe file I/O operations for Excel workbooks."""

from __future__ import annotations

from collections import OrderedDict
from collections.abc import Iterator
from contextlib import ExitStack, contextmanager
import logging
import math
import os
from pathlib import Path
import re
import threading
import time
import uuid
import xml.etree.ElementTree as ET
import xml.parsers.expat
import xml.sax
import zipfile
import zlib
from typing import TYPE_CHECKING, Any, BinaryIO, Final, Literal

import defusedxml.ElementTree as DEFUSED_ET
import defusedxml.expatreader
from defusedxml.common import DefusedXmlException
import openpyxl
import openpyxl.xml
from openpyxl.utils.exceptions import InvalidFileException

from excel_mcp.core.ooxml_formulas import (
    apply_dynamic_array_metadata,
    extract_existing_metadata_xml,
)
from excel_mcp.exceptions import SheetNotFoundError, ValidationError, WorkbookError
from excel_mcp.utils.cell_utils import parse_cell_range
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
MAX_XLSX_ENTRIES: Final[int] = 10_000
MAX_XLSX_UNCOMPRESSED_BYTES: Final[int] = 250 * 1024 * 1024
MAX_XLSX_COMPRESSION_RATIO: Final[float] = 100.0
_RATIO_CHECK_MIN_BYTES: Final[int] = 1024 * 1024
_ZIP_READ_CHUNK_SIZE: Final[int] = 64 * 1024
MAX_XLSX_MERGE_CELLS: Final[int] = 10_000
MAX_XLSX_MERGE_AREA: Final[int] = 100_000
MAX_XLSX_HYPERLINKS: Final[int] = 10_000
MAX_XLSX_HYPERLINK_AREA: Final[int] = 100_000
MAX_XLSX_CELLS: Final[int] = 1_000_000
MAX_XLSX_ROWS: Final[int] = 250_000
MAX_XLSX_SHARED_STRINGS: Final[int] = 500_000
MAX_XLSX_STYLE_ELEMENTS: Final[int] = 100_000
MAX_XLSX_CONDITIONAL_FORMATTINGS: Final[int] = 10_000
MAX_XLSX_DATA_VALIDATIONS: Final[int] = 10_000
MAX_XLSX_DEFINED_NAMES: Final[int] = 10_000
MAX_XLSX_XML_DEPTH: Final[int] = 256
MAX_WORKSHEET_XML_BYTES: Final[int] = 50 * 1024 * 1024
_OLE2_MAGIC: Final[bytes] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_REQUIRED_OOXML_ENTRIES: Final[tuple[str, ...]] = (
    "[Content_Types].xml",
    "xl/workbook.xml",
)

_METADATA_XML_MEMBERS: Final[frozenset[str]] = frozenset(
    {
        "xl/sharedstrings.xml",
        "xl/styles.xml",
        "xl/calcchain.xml",
        "xl/workbook.xml",
        "xl/metadata.xml",
    }
)
_VALIDATION_CACHE_MAX_ENTRIES: Final[int] = 128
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


def _ensure_defusedxml_enabled() -> None:
    """Ensure defusedxml is active in openpyxl before loading any workbook."""
    if not bool(getattr(openpyxl.xml, "DEFUSEDXML", False)):
        raise ValidationError(
            "defusedxml protection is not enabled in openpyxl (openpyxl.xml.DEFUSEDXML is False)."
        )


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
    """Compute cell count for an A1 or A1:B2 reference, failing closed on invalid input."""
    cleaned = ref_str.replace("$", "").strip()
    if not cleaned:
        raise ValidationError("Empty cell range reference in worksheet XML.")
    parts = cleaned.split(":")
    if len(parts) > 2:
        raise ValidationError(f"Invalid cell range reference '{ref_str}'.")
    if len(parts) == 2:
        start_part, end_part = parts
        try:
            start_row, start_col, s_end_r, s_end_c = parse_cell_range(start_part)
            end_row, end_col, e_end_r, e_end_c = parse_cell_range(end_part)
        except ValueError as exc:
            raise ValidationError(f"Invalid cell range reference '{ref_str}'.") from exc
        if (
            s_end_r is not None
            or s_end_c is not None
            or e_end_r is not None
            or e_end_c is not None
        ):
            raise ValidationError(f"Invalid cell range reference '{ref_str}'.")
        return (abs(end_row - start_row) + 1) * (abs(end_col - start_col) + 1)
    try:
        parse_cell_range(cleaned)
    except ValueError as exc:
        raise ValidationError(f"Invalid cell range reference '{ref_str}'.") from exc
    return 1


def _local_tag_name(name: str) -> str:
    """Strip XML namespace URI or prefix from a tag name."""
    if "}" in name:
        return name.rsplit("}", 1)[-1]
    if ":" in name:
        return name.rsplit(":", 1)[-1]
    return name


class _XmlBoundsHandler:
    """Streaming SAX ContentHandler enforcing element count, area, and depth bounds."""

    def __init__(self, member_name: str, archive_name: str) -> None:
        self.member_name = member_name
        self.archive_name = archive_name
        lower_name = member_name.lstrip("/").lower()
        self.is_styles_xml = lower_name.endswith("styles.xml")
        self.seen_root = False
        self.depth = 0
        self.merge_cells = 0
        self.merge_area = 0
        self.hyperlinks = 0
        self.hyperlink_area = 0
        self.cells = 0
        self.rows = 0
        self.shared_strings = 0
        self.style_elements = 0
        self.conditional_formattings = 0
        self.cf_rules = 0
        self.data_validations = 0
        self.data_validation_blocks = 0
        self.defined_names = 0
        self.defined_name_blocks = 0

    def setDocumentLocator(self, locator: Any) -> None:
        return None

    def startDocument(self) -> None:
        return None

    def endDocument(self) -> None:
        return None

    def characters(self, content: str) -> None:
        return None

    def ignorableWhitespace(self, whitespace: str) -> None:
        return None

    def processingInstruction(self, target: str, data: str) -> None:
        return None

    def skippedEntity(self, name: str) -> None:
        return None

    def _raise_limit(self, label: str, limit: int) -> None:
        raise ValidationError(
            f"XML member '{self.member_name}' in '{self.archive_name}' exceeds {label} ({limit})."
        )

    def startElement(self, name: str, attrs: Mapping[str, str]) -> None:
        self.depth += 1
        if self.depth > MAX_XLSX_XML_DEPTH:
            self._raise_limit("XML nesting depth limit", MAX_XLSX_XML_DEPTH)

        local = _local_tag_name(name)
        if not self.seen_root:
            self.seen_root = True
            if local == "styleSheet":
                self.is_styles_xml = True

        if self.is_styles_xml:
            self.style_elements += 1
            if self.style_elements > MAX_XLSX_STYLE_ELEMENTS:
                self._raise_limit("styles.xml element limit", MAX_XLSX_STYLE_ELEMENTS)

        if local == "mergeCell":
            self.merge_cells += 1
            if self.merge_cells > MAX_XLSX_MERGE_CELLS:
                self._raise_limit("mergeCell limit", MAX_XLSX_MERGE_CELLS)
            ref = attrs.get("ref")
            if ref is None:
                raise ValidationError(
                    f"XML member '{self.member_name}' in '{self.archive_name}' has mergeCell without a 'ref' attribute."
                )
            self.merge_area += _range_area_from_ref(ref)
            if self.merge_area > MAX_XLSX_MERGE_AREA:
                raise ValidationError(
                    f"Worksheet '{self.member_name}' in '{self.archive_name}' exceeds mergeCell area limit ({MAX_XLSX_MERGE_AREA} cells)."
                )
        elif local == "hyperlink":
            self.hyperlinks += 1
            if self.hyperlinks > MAX_XLSX_HYPERLINKS:
                self._raise_limit("hyperlink limit", MAX_XLSX_HYPERLINKS)
            ref = attrs.get("ref")
            if ref is None:
                raise ValidationError(
                    f"XML member '{self.member_name}' in '{self.archive_name}' has hyperlink without a 'ref' attribute."
                )
            self.hyperlink_area += _range_area_from_ref(ref)
            if self.hyperlink_area > MAX_XLSX_HYPERLINK_AREA:
                raise ValidationError(
                    f"Worksheet '{self.member_name}' in '{self.archive_name}' exceeds hyperlink area limit ({MAX_XLSX_HYPERLINK_AREA} cells)."
                )
        elif local == "c":
            self.cells += 1
            if self.cells > MAX_XLSX_CELLS:
                self._raise_limit("<c> element limit", MAX_XLSX_CELLS)
        elif local == "row":
            self.rows += 1
            if self.rows > MAX_XLSX_ROWS:
                self._raise_limit("<row> element limit", MAX_XLSX_ROWS)
        elif local == "si":
            self.shared_strings += 1
            if self.shared_strings > MAX_XLSX_SHARED_STRINGS:
                self._raise_limit("sharedStrings limit", MAX_XLSX_SHARED_STRINGS)
        elif local == "conditionalFormatting":
            self.conditional_formattings += 1
            if self.conditional_formattings > MAX_XLSX_CONDITIONAL_FORMATTINGS:
                self._raise_limit(
                    "conditionalFormatting limit", MAX_XLSX_CONDITIONAL_FORMATTINGS
                )
        elif local == "cfRule":
            self.cf_rules += 1
            if self.cf_rules > MAX_XLSX_CONDITIONAL_FORMATTINGS:
                self._raise_limit(
                    "conditionalFormatting rule limit",
                    MAX_XLSX_CONDITIONAL_FORMATTINGS,
                )
        elif local == "dataValidation":
            self.data_validations += 1
            if self.data_validations > MAX_XLSX_DATA_VALIDATIONS:
                self._raise_limit("dataValidations limit", MAX_XLSX_DATA_VALIDATIONS)
        elif local == "dataValidations":
            self.data_validation_blocks += 1
            if self.data_validation_blocks > MAX_XLSX_DATA_VALIDATIONS:
                self._raise_limit("dataValidations limit", MAX_XLSX_DATA_VALIDATIONS)
        elif local == "definedName":
            self.defined_names += 1
            if self.defined_names > MAX_XLSX_DEFINED_NAMES:
                self._raise_limit("definedNames limit", MAX_XLSX_DEFINED_NAMES)
        elif local == "definedNames":
            self.defined_name_blocks += 1
            if self.defined_name_blocks > MAX_XLSX_DEFINED_NAMES:
                self._raise_limit("definedNames limit", MAX_XLSX_DEFINED_NAMES)

    def endElement(self, name: str) -> None:
        if self.depth > 0:
            self.depth -= 1


def _member_byte_limit(lower_name: str) -> int:
    """Return the per-member decompressed byte cap for a normalized archive path."""
    if lower_name.endswith(".xml") and lower_name not in _METADATA_XML_MEMBERS:
        return MAX_WORKSHEET_XML_BYTES
    return MAX_XLSX_UNCOMPRESSED_BYTES


def _is_xml_member(lower_name: str) -> bool:
    """Return True when an OOXML archive entry must be validated as XML."""
    return lower_name.endswith(".xml") or lower_name.endswith(".rels")


def _stream_validate_zip_sizes(
    zf: zipfile.ZipFile,
    infos: list[zipfile.ZipInfo],
    archive_name: str,
    archive_size: int,
) -> None:
    """Decompress every archive member in bounded chunks to enforce real byte and ratio limits."""
    total_actual_uncompressed = 0
    total_header_compressed = 0
    for info in infos:
        if info.is_dir():
            continue
        lower_name = info.filename.lstrip("/").lower()
        member_limit = _member_byte_limit(lower_name)
        member_actual = 0
        effective_member_compressed = (
            min(info.compress_size, archive_size) if info.compress_size > 0 else 0
        )
        total_header_compressed += info.compress_size

        try:
            with zf.open(info, "r") as member:
                while True:
                    chunk = member.read(_ZIP_READ_CHUNK_SIZE)
                    if not chunk:
                        break
                    chunk_len = len(chunk)
                    member_actual += chunk_len
                    total_actual_uncompressed += chunk_len
                    if member_actual > member_limit:
                        raise ValidationError(
                            f"Archive member '{info.filename}' in '{archive_name}' exceeds decompressed byte limit ({member_limit} bytes)."
                        )
                    if total_actual_uncompressed > MAX_XLSX_UNCOMPRESSED_BYTES:
                        raise ValidationError(
                            f"Archive '{archive_name}' decompressed size exceeds {MAX_XLSX_UNCOMPRESSED_BYTES} bytes."
                        )
                    if member_actual > _RATIO_CHECK_MIN_BYTES and (
                        effective_member_compressed == 0
                        or member_actual / effective_member_compressed
                        > MAX_XLSX_COMPRESSION_RATIO
                    ):
                        raise ValidationError(
                            f"Archive member '{info.filename}' in '{archive_name}' exceeds compression ratio limit."
                        )
                    if total_actual_uncompressed > _RATIO_CHECK_MIN_BYTES and (
                        archive_size == 0
                        or total_actual_uncompressed / archive_size
                        > MAX_XLSX_COMPRESSION_RATIO
                    ):
                        raise ValidationError(
                            f"Archive '{archive_name}' exceeds aggregate compression ratio limit."
                        )
        except (zipfile.BadZipFile, zlib.error, EOFError) as exc:
            raise ValidationError(
                f"Archive member '{info.filename}' in '{archive_name}' has invalid or tampered ZIP data."
            ) from exc

    effective_total_compressed = (
        min(total_header_compressed, archive_size)
        if total_header_compressed > 0
        else archive_size
    )
    if total_actual_uncompressed > _RATIO_CHECK_MIN_BYTES and (
        effective_total_compressed == 0
        or total_actual_uncompressed / effective_total_compressed
        > MAX_XLSX_COMPRESSION_RATIO
    ):
        raise ValidationError(
            f"Archive '{archive_name}' exceeds aggregate compression ratio limit."
        )


def _stream_validate_xml_member(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    archive_name: str,
) -> None:
    """Stream-parse an XML or .rels archive member with defusedxml security guards."""
    handler = _XmlBoundsHandler(info.filename, archive_name)
    parser = defusedxml.expatreader.create_parser(
        forbid_dtd=True,
        forbid_entities=True,
        forbid_external=True,
    )
    parser.setContentHandler(handler)
    try:
        with zf.open(info, "r") as member:
            while True:
                chunk = member.read(_ZIP_READ_CHUNK_SIZE)
                if not chunk:
                    break
                parser.feed(chunk)
        parser.close()
    except ValidationError:
        raise
    except DefusedXmlException as exc:
        raise ValidationError(
            f"XML member '{info.filename}' in '{archive_name}' contains forbidden XML construct ({type(exc).__name__})."
        ) from exc
    except (xml.sax.SAXParseException, xml.parsers.expat.ExpatError) as exc:
        raise WorkbookError(
            f"Malformed XML in member '{info.filename}' of '{archive_name}': {exc}"
        ) from exc
    except Exception as exc:
        raise ValidationError(
            f"XML member '{info.filename}' in '{archive_name}' failed XML validation: {type(exc).__name__}."
        ) from exc


def _validate_xlsx_archive(
    source: Path | BinaryIO,
    archive_name: str | None = None,
    *,
    archive_size: int | None = None,
    stat_key: _ArchiveStatKey | None = None,
) -> None:
    is_path = isinstance(source, Path)
    name = archive_name or (source.name if is_path else "workbook.xlsx")
    cache_key = stat_key if stat_key is not None else (_archive_stat_key(source) if is_path else None)
    if cache_key is not None and _is_archive_validated(cache_key):
        return

    if is_path:
        size = source.stat().st_size if archive_size is None else archive_size
    else:
        if archive_size is not None:
            size = archive_size
        else:
            source.seek(0, os.SEEK_END)
            size = source.tell()
        source.seek(0)

    if size == 0:
        raise WorkbookError(
            f"Workbook '{name}' is empty (0 bytes) and is not a valid .xlsx archive."
        )

    if is_path:
        with source.open("rb") as fh:
            header = fh.read(len(_OLE2_MAGIC))
    else:
        header = source.read(len(_OLE2_MAGIC))
        source.seek(0)

    if header.startswith(_OLE2_MAGIC):
        raise WorkbookError(
            f"Workbook '{name}' appears to be password-protected/encrypted or a legacy OLE2 (.xls) file, which is not supported."
        )

    if not zipfile.is_zipfile(source):
        if not is_path:
            source.seek(0)
        raise WorkbookError(
            f"Workbook '{name}' is not a valid ZIP/.xlsx archive (file may be plain text, corrupt, or truncated)."
        )
    if not is_path:
        source.seek(0)

    try:
        with zipfile.ZipFile(source, "r") as zf:
            infos = zf.infolist()
            if len(infos) > MAX_XLSX_ENTRIES:
                raise ValidationError(
                    f"Archive '{name}' has {len(infos)} entries, exceeding limit of {MAX_XLSX_ENTRIES}."
                )
            total_header_uncompressed = 0
            for info in infos:
                total_header_uncompressed += info.file_size
                if total_header_uncompressed > MAX_XLSX_UNCOMPRESSED_BYTES:
                    raise ValidationError(
                        f"Archive '{name}' decompressed size exceeds {MAX_XLSX_UNCOMPRESSED_BYTES} bytes."
                    )
            _stream_validate_zip_sizes(zf, infos, name, size)
            for info in infos:
                if info.is_dir():
                    continue
                lower_name = info.filename.lstrip("/").lower()
                if _is_xml_member(lower_name):
                    _stream_validate_xml_member(zf, info, name)
            member_names = {info.filename.lstrip("/").lower() for info in infos}
            missing_entries = [
                entry
                for entry in _REQUIRED_OOXML_ENTRIES
                if entry.lower() not in member_names
            ]
            if missing_entries:
                missing_str = ", ".join(missing_entries)
                raise WorkbookError(
                    f"Workbook '{name}' is not a valid .xlsx archive (missing required entries: {missing_str})."
                )
    except (zipfile.BadZipFile, EOFError, zlib.error) as exc:
        raise WorkbookError(
            f"Workbook '{name}' is corrupt or truncated and cannot be read as a valid .xlsx archive: {exc}"
        ) from exc

    if not is_path:
        source.seek(0)
    if cache_key is not None and (not is_path or _archive_stat_key(source) == cache_key):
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


_REQUIRED_OOXML_PARTS: Final[frozenset[str]] = frozenset(
    {
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
    }
)


def _verify_saved_xlsx_archive(source: Path | BinaryIO, archive_name: str) -> None:
    """Verify ZIP integrity, required OOXML parts, and XML well-formedness before replacing target."""
    if not isinstance(source, Path):
        source.seek(0)
    try:
        with zipfile.ZipFile(source, "r") as zf:
            bad_member = zf.testzip()
            if bad_member is not None:
                raise ValidationError(
                    f"Saved workbook '{archive_name}' failed ZIP CRC check for member '{bad_member}'."
                )
            infos = zf.infolist()
            member_names = {info.filename.lstrip("/") for info in infos}
            missing_parts = sorted(_REQUIRED_OOXML_PARTS - member_names)
            if missing_parts:
                raise ValidationError(
                    f"Saved workbook '{archive_name}' is missing required OOXML parts: {', '.join(missing_parts)}."
                )
            for info in infos:
                lower_name = info.filename.lstrip("/").lower()
                if not (lower_name.endswith(".xml") or lower_name.endswith(".rels")):
                    continue
                with zf.open(info, "r") as member:
                    data = member.read()
                try:
                    DEFUSED_ET.fromstring(data)
                except (ET.ParseError, DefusedXmlException) as exc:
                    raise ValidationError(
                        f"Saved workbook '{archive_name}' contains malformed XML in '{info.filename}': {exc}"
                    ) from exc
    except (zipfile.BadZipFile, OSError) as exc:
        raise ValidationError(
            f"Saved workbook '{archive_name}' is not a valid ZIP archive: {exc}"
        ) from exc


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
                existing_metadata_xml: bytes | None = getattr(
                    wb, "_excel_mcp_existing_metadata_xml", None
                )
                apply_dynamic_array_metadata(
                    normalized_path.parent / temp_name,
                    existing_metadata_xml=existing_metadata_xml,
                )
                verify_fd = os.open(
                    temp_name,
                    os.O_RDONLY | getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_CLOEXEC", 0),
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
            existing_metadata_xml: bytes | None = getattr(
                wb, "_excel_mcp_existing_metadata_xml", None
            )
            apply_dynamic_array_metadata(
                temp_path, existing_metadata_xml=existing_metadata_xml
            )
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
