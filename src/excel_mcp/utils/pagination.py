"""Pure pagination validation, text truncation, and response budget helpers.

This module is intentionally free of openpyxl and excel_mcp.core.* imports
so it can be shared across utils/, core/, models/, and tools/ without circularity.
"""

from __future__ import annotations

import json
from typing import Any, Final

from excel_mcp.exceptions.exception_core import ValidationError

# Read data budgets
DEFAULT_READ_LIMIT: Final[int] = 100
MAX_READ_LIMIT: Final[int] = 1_000
DEFAULT_READ_MAX_BYTES: Final[int] = 65_536
MAX_READ_BYTES: Final[int] = 1_048_576
DEFAULT_MAX_CELL_CHARS: Final[int] = 1_000
MAX_CELL_CHARS_LIMIT: Final[int] = 32_767

# Search budgets
DEFAULT_SEARCH_LIMIT: Final[int] = 100
MAX_SEARCH_RESULTS: Final[int] = 500

# Profile budgets
DEFAULT_PROFILE_COL_LIMIT: Final[int] = 50
MAX_PROFILE_COL_LIMIT: Final[int] = 200
DEFAULT_SAMPLE_CHARS: Final[int] = 120

# Directory listing budgets
DEFAULT_LIST_LIMIT: Final[int] = 100
MAX_LIST_LIMIT: Final[int] = 500

# Workbook sheet pagination budgets
DEFAULT_SHEET_LIMIT: Final[int] = 50
MAX_SHEET_LIMIT: Final[int] = 200

DEFAULT_TRUNCATION_SUFFIX: Final[str] = "..."


def _assert_non_bool_int(value: object, name: str) -> int:
    """Validate that a parameter is an integer and not a bool."""
    if isinstance(value, bool) or not isinstance(value, int):
        raise ValidationError(f"{name} must be an integer.")
    return value


def validate_offset(offset: int, *, name: str = "offset") -> int:
    """Validate a zero-based pagination offset."""
    parsed = _assert_non_bool_int(offset, name)
    if parsed < 0:
        raise ValidationError(f"{name} must be >= 0.")
    return parsed


def validate_limit(
    limit: int | None,
    *,
    default: int,
    maximum: int,
    name: str = "limit",
) -> int:
    """Validate a positive pagination limit against a safe upper ceiling."""
    if limit is None:
        return default
    parsed = _assert_non_bool_int(limit, name)
    if parsed < 1:
        raise ValidationError(f"{name} must be >= 1.")
    if parsed > maximum:
        raise ValidationError(f"{name} must be <= {maximum}.")
    return parsed


def validate_max_chars(
    max_chars: int | None,
    *,
    default: int | None = None,
    maximum: int = MAX_CELL_CHARS_LIMIT,
    name: str = "max_cell_chars",
) -> int | None:
    """Validate a per-cell or per-sample character budget."""
    if max_chars is None:
        return default
    parsed = _assert_non_bool_int(max_chars, name)
    if parsed < 1:
        raise ValidationError(f"{name} must be >= 1.")
    if parsed > maximum:
        raise ValidationError(f"{name} must be <= {maximum}.")
    return parsed


def validate_max_bytes(
    max_bytes: int | None,
    *,
    default: int = DEFAULT_READ_MAX_BYTES,
    maximum: int = MAX_READ_BYTES,
    name: str = "max_bytes",
) -> int:
    """Validate a response byte budget."""
    if max_bytes is None:
        return default
    parsed = _assert_non_bool_int(max_bytes, name)
    if parsed < 1:
        raise ValidationError(f"{name} must be >= 1.")
    if parsed > maximum:
        raise ValidationError(f"{name} must be <= {maximum}.")
    return parsed


def truncate_text(
    value: Any,
    max_chars: int | None,
    *,
    suffix: str = DEFAULT_TRUNCATION_SUFFIX,
) -> tuple[Any, bool]:
    """Truncate string values exceeding max_chars with an indicator suffix."""
    if max_chars is None or not isinstance(value, str):
        return value, False
    if len(value) <= max_chars:
        return value, False
    if max_chars <= len(suffix):
        return value[:max_chars], True
    return value[: max_chars - len(suffix)] + suffix, True


def estimate_json_bytes(value: Any) -> int:
    """Estimate the serialized UTF-8 JSON byte footprint of a Python value."""
    return len(
        json.dumps(
            value, default=str, ensure_ascii=False, separators=(",", ":")
        ).encode("utf-8")
    )


def build_pagination_metadata(
    *,
    offset: int,
    limit: int,
    returned: int,
    total: int | None = None,
    has_more: bool,
    truncated: bool,
    next_offset: int | None = None,
    next_cursor: str | None = None,
) -> dict[str, Any]:
    """Build a uniform pagination metadata dictionary shared across read tools."""
    return {
        "offset": offset,
        "limit": limit,
        "returned": returned,
        "total": total,
        "has_more": has_more,
        "truncated": truncated,
        "next_offset": next_offset,
        "next_cursor": next_cursor,
    }
