"""Tools exceptions for the MCP Excel Office tools module.

These exceptions are used by the tools layer for handling
errors related to Excel operations at the tool/interface level.
"""

from __future__ import annotations

import logging
import os
from pathlib import Path, PureWindowsPath
import re
from typing import Any

from excel_mcp.exceptions.exception_core import (
    CoreError,
    DataError,
    PivotError,
    SheetError,
    ValidationError,
    WorkbookError,
)
from excel_mcp.utils.paths import resolve_allowed_directories

logger = logging.getLogger(__name__)

_WINDOWS_DRIVE_ABS_RE = re.compile(r"^[A-Za-z]:[\\/]")
_QUOTED_ABS_PATH_RE = re.compile(
    r"(?P<quote>['\"])(?P<path>(?:[A-Za-z]:[\\/]|/(?!/)|\\\\)[^'\"\r\n]+)(?P=quote)"
)
_UNQUOTED_POSIX_ABS_PATH_RE = re.compile(
    r"(?<![A-Za-z0-9_.:/])/(?:[^\s'\"`<>|,;()[\]{}]+/)*[^\s'\"`<>|,;()[\]{}]+"
)
_UNQUOTED_WIN_ABS_PATH_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:[A-Za-z]:[\\/]|\\\\)[^\s'\"`<>|,;()[\]{}]+"
)
_CONTROL_CHAR_RE = re.compile(r"[\x00-\x1f\x7f]")
_CONTROL_ESCAPES = {"\r": r"\r", "\n": r"\n", "\t": r"\t"}


def _safe_allowed_roots() -> list[str]:
    """Return allowed directory roots sorted longest-first without raising."""
    try:
        roots = resolve_allowed_directories()
    except Exception:
        return []
    return sorted(roots, key=len, reverse=True)


def _basename_or_redacted(raw_path: str) -> str:
    """Return the final path component or a redaction placeholder."""
    if _WINDOWS_DRIVE_ABS_RE.match(raw_path) or "\\" in raw_path:
        name = PureWindowsPath(raw_path).name
    else:
        name = Path(raw_path).name
    return name or "<redacted-path>"


def _is_absolute_host_path(raw: str) -> bool:
    """Return True if raw looks like a POSIX, Windows drive, or UNC absolute path."""
    return (
        raw.startswith("/")
        or raw.startswith("\\\\")
        or bool(_WINDOWS_DRIVE_ABS_RE.match(raw))
    )


def sanitize_display_path(value: str | Path | None) -> str | None:
    """Redact host filesystem prefixes from a filename/path returned to clients."""
    if value is None:
        return None
    raw = str(value)
    if not raw.strip() or not _is_absolute_host_path(raw):
        return raw

    roots = _safe_allowed_roots()
    if roots:
        try:
            candidate = Path(raw)
            resolved_candidate = candidate.resolve()
        except OSError:
            candidate = None
            resolved_candidate = None

        if candidate is not None:
            for root in roots:
                root_path = Path(root)
                for probe in (candidate, resolved_candidate):
                    if probe is None:
                        continue
                    if probe == root_path:
                        return "."
                    if probe.is_relative_to(root_path):
                        return probe.relative_to(root_path).as_posix()

    return _basename_or_redacted(raw)


def sanitize_error_message(message: str) -> str:
    """Strip host directory prefixes and absolute paths from client error messages."""
    sanitized = message
    for root in _safe_allowed_roots():
        variants = {root, root.replace("\\", "/")}
        for variant in sorted(variants, key=len, reverse=True):
            if not variant:
                continue
            rel_pattern = re.compile(
                re.escape(variant) + r"[\\/]([^\s'\"`<>|,;()[\]{}]+)"
            )
            sanitized = rel_pattern.sub(
                lambda m: m.group(1).replace("\\", "/"), sanitized
            )
            sanitized = sanitized.replace(variant, "<allowed-dir>")

    def _replace_quoted(match: re.Match[str]) -> str:
        quote = match.group("quote")
        return f"{quote}{_basename_or_redacted(match.group('path'))}{quote}"

    sanitized = _QUOTED_ABS_PATH_RE.sub(_replace_quoted, sanitized)
    sanitized = _UNQUOTED_WIN_ABS_PATH_RE.sub(
        lambda m: _basename_or_redacted(m.group(0)), sanitized
    )
    sanitized = _UNQUOTED_POSIX_ABS_PATH_RE.sub(
        lambda m: _basename_or_redacted(m.group(0)), sanitized
    )
    return sanitized


def sanitize_log_value(value: Any) -> str:
    """Escape control characters to prevent log line injection."""
    text = str(value)
    return _CONTROL_CHAR_RE.sub(
        lambda m: _CONTROL_ESCAPES.get(m.group(0), f"\\x{ord(m.group(0)):02x}"),
        text,
    )


# Unify tool and core exception hierarchies so legacy tool handlers catch core errors.
ExcelMCPError = CoreError


class FormattingError(ExcelMCPError):
    """Raised when formatting operations fail."""

    pass


class CalculationError(ExcelMCPError):
    """Raised when formula calculations fail."""

    pass


class ChartError(ExcelMCPError):
    """Raised when chart operations fail."""

    pass


__all__ = [
    "ExcelMCPError",
    "WorkbookError",
    "SheetError",
    "DataError",
    "ValidationError",
    "FormattingError",
    "CalculationError",
    "PivotError",
    "ChartError",
    "ExceptionTool",
    "sanitize_display_path",
    "sanitize_error_message",
    "sanitize_log_value",
]


class ExceptionTool:
    """Centralized error handling and standardized response generator for MCP tools."""

    @staticmethod
    def handle_error(
        error: Exception,
        filename: str | None = None,
        operation: str | None = None,
    ) -> dict[str, Any]:
        """Convert exceptions into clean, structured dictionaries for LLM consumption."""
        safe_filename = sanitize_display_path(filename)
        safe_message = sanitize_error_message(str(error))
        logger.error(
            "Error during %s on %s: %s",
            sanitize_log_value(operation or "operation"),
            sanitize_log_value(safe_filename or "file"),
            sanitize_log_value(safe_message),
            exc_info=True,
        )
        return {
            "status": "error",
            "message": safe_message,
            "operation": operation or "unknown",
            "filename": safe_filename,
            "error_type": type(error).__name__,
        }
