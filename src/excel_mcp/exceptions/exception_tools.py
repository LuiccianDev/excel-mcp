"""Tools exceptions for the MCP Excel Office tools module.

These exceptions are used by the tools layer for handling
errors related to Excel operations at the tool/interface level.
"""

from __future__ import annotations

import logging
from typing import Any

from excel_mcp.exceptions.exception_core import (
    CoreError,
    DataError,
    PivotError,
    SheetError,
    ValidationError,
    WorkbookError,
)

logger = logging.getLogger(__name__)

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
        logger.error(
            f"Error during {operation or 'operation'} on {filename or 'file'}: {error}",
            exc_info=True,
        )
        return build_error_response(
            str(error) or type(error).__name__,
            error_type=type(error).__name__,
            operation=operation,
            filename=filename,
            details=details,
        )
