"""Pure response envelope constructors and payload compaction helpers."""

from __future__ import annotations

from typing import Any

from excel_mcp.exceptions.exception_tools import ExceptionTool


def success_response(
    data: Any,
    *,
    message: str | None = None,
) -> dict[str, Any]:
    """Build a standardized success response envelope."""
    payload: dict[str, Any] = {
        "status": "success",
        "data": data,
    }
    if message:
        payload["message"] = message
    return payload


def error_response(
    error: Exception,
    *,
    filename: str | None = None,
    operation: str | None = None,
) -> dict[str, Any]:
    """Build a standardized error response via ExceptionTool.handle_error."""
    return ExceptionTool.handle_error(error, filename=filename, operation=operation)


def compact_payload(value: Any) -> Any:
    """Recursively omit None-valued dictionary keys while preserving None list cells."""
    if isinstance(value, dict):
        return {k: compact_payload(v) for k, v in value.items() if v is not None}
    if isinstance(value, list):
        return [
            compact_payload(item) if isinstance(item, dict | list) else item
            for item in value
        ]
    return value
