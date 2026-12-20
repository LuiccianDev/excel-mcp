"""OOXML archive validation, bounds checking, and bounded validation caching."""

from __future__ import annotations

from collections.abc import Mapping
import os
from pathlib import Path
import xml.parsers.expat
import xml.sax
import zipfile
import zlib
from typing import Any, BinaryIO, Final

import defusedxml.expatreader
from defusedxml.common import DefusedXmlException
import openpyxl.xml

from excel_mcp.core._io_archive_limits import (
    ArchiveValidationLimits,
    resolve_archive_limits,
)
from excel_mcp.core._io_archive_verify import (
    _ArchiveStatKey as _ArchiveStatKey,
    _REQUIRED_OOXML_PARTS as _REQUIRED_OOXML_PARTS,
    _VALIDATION_CACHE_MAX_ENTRIES as _VALIDATION_CACHE_MAX_ENTRIES,
    _archive_stat_key as _archive_stat_key,
    _invalidate_validation_cache as _invalidate_validation_cache,
    _is_archive_validated as _is_archive_validated,
    _mark_archive_validated as _mark_archive_validated,
    _stream_verify_member_crc as _stream_verify_member_crc,
    _stream_verify_xml_well_formed as _stream_verify_xml_well_formed,
    _validation_cache as _validation_cache,
    _validation_cache_lock as _validation_cache_lock,
    _verify_saved_xlsx_archive as _verify_saved_xlsx_archive,
)
from excel_mcp.exceptions import ValidationError, WorkbookError
from excel_mcp.utils.cell_utils import parse_cell_range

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
_FORBIDDEN_XML_BYTES_LOWER: Final[tuple[bytes, ...]] = (b"<!doctype", b"<!entity")
_FORBIDDEN_SCAN_OVERLAP: Final[int] = 16


def _ensure_defusedxml_enabled() -> None:
    """Ensure defusedxml is active in openpyxl before loading any workbook."""
    if not bool(getattr(openpyxl.xml, "DEFUSEDXML", False)):
        raise ValidationError(
            "defusedxml protection is not enabled in openpyxl (openpyxl.xml.DEFUSEDXML is False)."
        )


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

    def __init__(
        self,
        member_name: str,
        archive_name: str,
        limits: ArchiveValidationLimits | None = None,
    ) -> None:
        self.member_name = member_name
        self.archive_name = archive_name
        self.limits = limits or ArchiveValidationLimits(
            max_rows=MAX_XLSX_ROWS,
            max_cells=MAX_XLSX_CELLS,
            max_worksheet_xml_bytes=MAX_WORKSHEET_XML_BYTES,
            max_uncompressed_bytes=MAX_XLSX_UNCOMPRESSED_BYTES,
            max_shared_strings=MAX_XLSX_SHARED_STRINGS,
            max_compression_ratio=MAX_XLSX_COMPRESSION_RATIO,
        )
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
            if self.cells > self.limits.max_cells:
                self._raise_limit("<c> element limit", self.limits.max_cells)
        elif local == "row":
            self.rows += 1
            if self.rows > self.limits.max_rows:
                self._raise_limit("<row> element limit", self.limits.max_rows)
        elif local == "si":
            self.shared_strings += 1
            if self.shared_strings > self.limits.max_shared_strings:
                self._raise_limit("sharedStrings limit", self.limits.max_shared_strings)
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


def _member_byte_limit(
    lower_name: str, limits: ArchiveValidationLimits | None = None
) -> int:
    """Return the per-member decompressed byte cap for a normalized archive path."""
    ws_limit = (
        limits.max_worksheet_xml_bytes
        if limits is not None
        else MAX_WORKSHEET_XML_BYTES
    )
    total_limit = (
        limits.max_uncompressed_bytes
        if limits is not None
        else MAX_XLSX_UNCOMPRESSED_BYTES
    )
    if lower_name.endswith(".xml") and lower_name not in _METADATA_XML_MEMBERS:
        return ws_limit
    return total_limit


def _is_xml_member(lower_name: str) -> bool:
    """Return True when an OOXML archive entry must be validated as XML."""
    return lower_name.endswith(".xml") or lower_name.endswith(".rels")


def _is_worksheet_xml_member(lower_name: str) -> bool:
    """Return True for OOXML worksheet XML entries (xl/worksheets/*.xml)."""
    return lower_name.startswith("xl/worksheets/") and lower_name.endswith(".xml")


def _stream_validate_zip_sizes(
    zf: zipfile.ZipFile,
    infos: list[zipfile.ZipInfo],
    archive_name: str,
    archive_size: int,
    limits: ArchiveValidationLimits | None = None,
    *,
    scan_dtd_bytes: bool = False,
) -> None:
    """Decompress every archive member in bounded chunks to enforce real byte and ratio limits."""
    total_cap = (
        limits.max_uncompressed_bytes
        if limits is not None
        else MAX_XLSX_UNCOMPRESSED_BYTES
    )
    ratio_cap = (
        limits.max_compression_ratio
        if limits is not None
        else MAX_XLSX_COMPRESSION_RATIO
    )
    total_actual_uncompressed = 0
    total_header_compressed = 0
    for info in infos:
        if info.is_dir():
            continue
        lower_name = info.filename.lstrip("/").lower()
        check_dtd = scan_dtd_bytes and _is_worksheet_xml_member(lower_name)
        member_limit = _member_byte_limit(lower_name, limits)
        member_actual = 0
        tail = b""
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
                    if check_dtd:
                        window = (tail + chunk).lower()
                        for marker in _FORBIDDEN_XML_BYTES_LOWER:
                            if marker in window:
                                raise ValidationError(
                                    f"XML member '{info.filename}' in '{archive_name}' contains forbidden XML construct ({marker.decode('ascii')})."
                                )
                        tail = window[-_FORBIDDEN_SCAN_OVERLAP:]
                    chunk_len = len(chunk)
                    member_actual += chunk_len
                    total_actual_uncompressed += chunk_len
                    if member_actual > member_limit:
                        raise ValidationError(
                            f"Archive member '{info.filename}' in '{archive_name}' exceeds decompressed byte limit ({member_limit} bytes)."
                        )
                    if total_actual_uncompressed > total_cap:
                        raise ValidationError(
                            f"Archive '{archive_name}' decompressed size exceeds {total_cap} bytes."
                        )
                    if member_actual > _RATIO_CHECK_MIN_BYTES and (
                        effective_member_compressed == 0
                        or member_actual / effective_member_compressed > ratio_cap
                    ):
                        raise ValidationError(
                            f"Archive member '{info.filename}' in '{archive_name}' exceeds compression ratio limit."
                        )
                    if total_actual_uncompressed > _RATIO_CHECK_MIN_BYTES and (
                        archive_size == 0
                        or total_actual_uncompressed / archive_size > ratio_cap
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
        or total_actual_uncompressed / effective_total_compressed > ratio_cap
    ):
        raise ValidationError(
            f"Archive '{archive_name}' exceeds aggregate compression ratio limit."
        )


def _stream_validate_xml_member(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    archive_name: str,
    limits: ArchiveValidationLimits | None = None,
) -> None:
    """Stream-parse an XML or .rels archive member with defusedxml security guards."""
    handler = _XmlBoundsHandler(info.filename, archive_name, limits=limits)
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
    streaming_read: bool = False,
    rust_fast_worksheet_scan: bool = False,
) -> None:
    name = archive_name or (
        source.name if isinstance(source, Path) else "workbook.xlsx"
    )
    cache_key = (
        stat_key
        if stat_key is not None
        else (_archive_stat_key(source) if isinstance(source, Path) else None)
    )
    if cache_key is not None and _is_archive_validated(
        cache_key,
        streaming_read=streaming_read,
        rust_fast_worksheet_scan=rust_fast_worksheet_scan,
    ):
        return
    limits = resolve_archive_limits(
        streaming_read=streaming_read,
        default_max_rows=MAX_XLSX_ROWS,
        default_max_cells=MAX_XLSX_CELLS,
        default_max_worksheet_xml_bytes=MAX_WORKSHEET_XML_BYTES,
        default_max_uncompressed_bytes=MAX_XLSX_UNCOMPRESSED_BYTES,
        default_max_shared_strings=MAX_XLSX_SHARED_STRINGS,
        default_max_compression_ratio=MAX_XLSX_COMPRESSION_RATIO,
    )

    if isinstance(source, Path):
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

    if isinstance(source, Path):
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
        if not isinstance(source, Path):
            source.seek(0)
        raise WorkbookError(
            f"Workbook '{name}' is not a valid ZIP/.xlsx archive (file may be plain text, corrupt, or truncated)."
        )
    if not isinstance(source, Path):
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
                if total_header_uncompressed > limits.max_uncompressed_bytes:
                    raise ValidationError(
                        f"Archive '{name}' decompressed size exceeds {limits.max_uncompressed_bytes} bytes."
                    )
            _stream_validate_zip_sizes(
                zf,
                infos,
                name,
                size,
                limits=limits,
                scan_dtd_bytes=(streaming_read and rust_fast_worksheet_scan),
            )
            for info in infos:
                if info.is_dir():
                    continue
                lower_name = info.filename.lstrip("/").lower()
                if not _is_xml_member(lower_name):
                    continue
                if (
                    streaming_read
                    and rust_fast_worksheet_scan
                    and _is_worksheet_xml_member(lower_name)
                ):
                    continue
                _stream_validate_xml_member(zf, info, name, limits=limits)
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

    if not isinstance(source, Path):
        source.seek(0)
    if cache_key is not None and (
        not isinstance(source, Path) or _archive_stat_key(source) == cache_key
    ):
        _mark_archive_validated(
            cache_key,
            streaming_read=streaming_read,
            rust_fast_worksheet_scan=rust_fast_worksheet_scan,
        )
