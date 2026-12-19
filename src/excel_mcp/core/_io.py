"""Atomic and safe file I/O operations for Excel workbooks."""

from __future__ import annotations

from collections.abc import Iterator, Mapping
from contextlib import contextmanager
import os
from pathlib import Path
import uuid
import zipfile
import zlib
from typing import TYPE_CHECKING, Any, Final, Literal

import defusedxml.expatreader
from defusedxml.common import DefusedXmlException
import openpyxl
import openpyxl.xml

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

_METADATA_XML_MEMBERS: Final[frozenset[str]] = frozenset(
    {
        "xl/sharedstrings.xml",
        "xl/styles.xml",
        "xl/calcchain.xml",
        "xl/workbook.xml",
    }
)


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
    except Exception as exc:
        raise ValidationError(
            f"XML member '{info.filename}' in '{archive_name}' failed XML validation: {type(exc).__name__}."
        ) from exc


def _validate_xlsx_archive(path: Path) -> None:
    if not zipfile.is_zipfile(path):
        return
    archive_size = path.stat().st_size
    with zipfile.ZipFile(path, "r") as zf:
        infos = zf.infolist()
        if len(infos) > MAX_XLSX_ENTRIES:
            raise ValidationError(
                f"Archive '{path.name}' has {len(infos)} entries, exceeding limit of {MAX_XLSX_ENTRIES}."
            )
        total_header_uncompressed = 0
        for info in infos:
            total_header_uncompressed += info.file_size
            if total_header_uncompressed > MAX_XLSX_UNCOMPRESSED_BYTES:
                raise ValidationError(
                    f"Archive '{path.name}' decompressed size exceeds {MAX_XLSX_UNCOMPRESSED_BYTES} bytes."
                )
        _stream_validate_zip_sizes(zf, infos, path.name, archive_size)
        for info in infos:
            if info.is_dir():
                continue
            lower_name = info.filename.lstrip("/").lower()
            if _is_xml_member(lower_name):
                _stream_validate_xml_member(zf, info, path.name)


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
        _ensure_defusedxml_enabled()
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
        return dest
    finally:
        if temp_path.exists():
            try:
                temp_path.unlink()
            except OSError:
                pass
