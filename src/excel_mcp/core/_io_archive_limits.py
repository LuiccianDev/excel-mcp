"""Configurable OOXML bounds for large-file streaming read sessions."""

from __future__ import annotations

from dataclasses import dataclass
import os
from typing import Final

from excel_mcp.exceptions import ValidationError

DEFAULT_STREAMING_MAX_ROWS: Final[int] = 1_048_576
DEFAULT_STREAMING_MAX_CELLS: Final[int] = 64_000_000
DEFAULT_STREAMING_MAX_WORKSHEET_BYTES: Final[int] = 512 * 1024 * 1024
DEFAULT_STREAMING_MAX_UNCOMPRESSED_BYTES: Final[int] = 512 * 1024 * 1024
DEFAULT_STREAMING_MAX_SHARED_STRINGS: Final[int] = 2_000_000
DEFAULT_STREAMING_MAX_COMPRESSION_RATIO: Final[float] = 250.0

_HARD_MAX_ROWS: Final[int] = 1_048_576
_HARD_MAX_CELLS: Final[int] = 1_048_576 * 16_384
_HARD_MAX_BYTES: Final[int] = 2 * 1024 * 1024 * 1024
_HARD_MAX_COMPRESSION_RATIO: Final[float] = 500.0


@dataclass(frozen=True, slots=True)
class ArchiveValidationLimits:
    """Effective OOXML validation limits for a single archive scan."""

    max_rows: int
    max_cells: int
    max_worksheet_xml_bytes: int
    max_uncompressed_bytes: int
    max_shared_strings: int
    max_compression_ratio: float


def _parse_positive_int_env(name: str, default: int, hard_max: int) -> int:
    raw = os.environ.get(name, "").strip()
    if not raw:
        return default
    try:
        value = int(raw)
    except ValueError as exc:
        raise ValidationError(f"{name} must be a positive integer.") from exc
    if value < 1 or value > hard_max:
        raise ValidationError(f"{name} must be between 1 and {hard_max}.")
    return value


def _parse_positive_float_env(name: str, default: float, hard_max: float) -> float:
    raw = os.environ.get(name, "").strip()
    if not raw:
        return default
    try:
        value = float(raw)
    except ValueError as exc:
        raise ValidationError(f"{name} must be a positive number.") from exc
    if value < 1.0 or value > hard_max:
        raise ValidationError(f"{name} must be between 1.0 and {hard_max}.")
    return value


def resolve_archive_limits(
    *,
    streaming_read: bool,
    default_max_rows: int,
    default_max_cells: int,
    default_max_worksheet_xml_bytes: int,
    default_max_uncompressed_bytes: int,
    default_max_shared_strings: int,
    default_max_compression_ratio: float = 100.0,
) -> ArchiveValidationLimits:
    """Return strict edit/DOM limits by default or bounded streaming-read limits."""
    if not streaming_read:
        return ArchiveValidationLimits(
            max_rows=default_max_rows,
            max_cells=default_max_cells,
            max_worksheet_xml_bytes=default_max_worksheet_xml_bytes,
            max_uncompressed_bytes=default_max_uncompressed_bytes,
            max_shared_strings=default_max_shared_strings,
            max_compression_ratio=default_max_compression_ratio,
        )

    max_rows = _parse_positive_int_env(
        "EXCEL_MCP_MAX_READ_ROWS",
        max(default_max_rows, DEFAULT_STREAMING_MAX_ROWS),
        _HARD_MAX_ROWS,
    )
    max_cells = _parse_positive_int_env(
        "EXCEL_MCP_MAX_READ_CELLS",
        max(default_max_cells, DEFAULT_STREAMING_MAX_CELLS),
        _HARD_MAX_CELLS,
    )
    max_ws_bytes = _parse_positive_int_env(
        "EXCEL_MCP_MAX_READ_SHEET_BYTES",
        max(default_max_worksheet_xml_bytes, DEFAULT_STREAMING_MAX_WORKSHEET_BYTES),
        _HARD_MAX_BYTES,
    )
    max_ratio = _parse_positive_float_env(
        "EXCEL_MCP_MAX_READ_COMPRESSION_RATIO",
        max(default_max_compression_ratio, DEFAULT_STREAMING_MAX_COMPRESSION_RATIO),
        _HARD_MAX_COMPRESSION_RATIO,
    )
    max_total_bytes = max(
        default_max_uncompressed_bytes,
        DEFAULT_STREAMING_MAX_UNCOMPRESSED_BYTES,
        max_ws_bytes,
    )
    max_sst = max(default_max_shared_strings, DEFAULT_STREAMING_MAX_SHARED_STRINGS)
    return ArchiveValidationLimits(
        max_rows=max_rows,
        max_cells=max_cells,
        max_worksheet_xml_bytes=max_ws_bytes,
        max_uncompressed_bytes=max_total_bytes,
        max_shared_strings=max_sst,
        max_compression_ratio=max_ratio,
    )
