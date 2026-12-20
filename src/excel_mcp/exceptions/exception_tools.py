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
    """Return allowed directory roots (resolved and raw aliases) sorted longest-first."""
    roots: set[str] = set()
    try:
        roots.update(resolve_allowed_directories())
    except Exception:
        pass
    for env_name in ("EXCEL_MCP_DIRS", "DIRECTORY"):
        val = os.environ.get(env_name, "")
        if val.strip():
            roots.update(item.strip() for item in val.split(",") if item.strip())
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


CANONICAL_ERROR_KEYS: frozenset[str] = frozenset(
    {"status", "message", "error_type", "operation", "filename", "details"}
)


def build_error_response(
    message: str,
    *,
    error_type: str = "ToolError",
    operation: str | None = None,
    filename: str | None = None,
    details: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build a canonical error envelope dictionary for MCP tools."""
    envelope: dict[str, Any] = {
        "status": "error",
        "message": message or error_type or "An error occurred",
        "error_type": error_type or "ToolError",
        "operation": operation or "unknown",
    }
    if filename is not None:
        envelope["filename"] = str(filename)
    if details:
        envelope["details"] = dict(details)
    return envelope


def normalize_error_payload(
    payload: dict[str, Any],
    *,
    operation: str | None = None,
    filename: str | None = None,
    default_error_type: str = "ToolError",
) -> dict[str, Any]:
    """Normalize any error dictionary into the canonical MCP error envelope."""
    raw_message = payload.get("message")
    legacy_error = payload.get("error")
    if isinstance(raw_message, str) and raw_message.strip():
        message = raw_message
    elif legacy_error is not None and str(legacy_error).strip():
        message = str(legacy_error)
    else:
        message = "An error occurred"

    raw_error_type = payload.get("error_type")
    error_type = (
        raw_error_type
        if isinstance(raw_error_type, str) and raw_error_type.strip()
        else default_error_type
    )

    resolved_operation: str
    if isinstance(operation, str) and operation.strip():
        resolved_operation = operation
    else:
        raw_operation = payload.get("operation")
        resolved_operation = (
            raw_operation
            if isinstance(raw_operation, str) and raw_operation.strip()
            else "unknown"
        )

    raw_filename = payload.get("filename")
    resolved_filename: str | None = (
        str(raw_filename)
        if raw_filename is not None
        else (str(filename) if filename is not None else None)
    )

    details: dict[str, Any] = {}
    raw_details = payload.get("details")
    if isinstance(raw_details, dict):
        details.update(raw_details)
    elif raw_details is not None:
        details["value"] = raw_details

    for key, value in payload.items():
        if key not in CANONICAL_ERROR_KEYS and key != "error" and value is not None:
            details[key] = value

    return build_error_response(
        message,
        error_type=error_type,
        operation=resolved_operation,
        filename=resolved_filename,
        details=details or None,
    )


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
    "CANONICAL_ERROR_KEYS",
    "build_error_response",
    "normalize_error_payload",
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
        details: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Convert exceptions into canonical error envelopes for LLM consumption."""
        safe_filename = sanitize_display_path(filename)
        safe_message = sanitize_error_message(str(error) or type(error).__name__)
        logger.error(
            "Error during %s on %s: %s",
            sanitize_log_value(operation or "operation"),
            sanitize_log_value(safe_filename or "file"),
            sanitize_log_value(safe_message),
            exc_info=True,
        )
        return build_error_response(
            safe_message,
            error_type=type(error).__name__,
            operation=operation,
            filename=safe_filename,
            details=details,
        )
