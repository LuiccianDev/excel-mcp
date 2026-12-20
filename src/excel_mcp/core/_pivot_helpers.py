"""Pure normalization, escaping, and key helpers for dynamic summary tables."""

from __future__ import annotations

from datetime import date, datetime
import re
from typing import Any, Final

from excel_mcp.exceptions.exception_core import ValidationError

_AGG_SUFFIXES: Final[tuple[str, ...]] = (
    " (sum)",
    " (average)",
    " (count)",
    " (min)",
    " (max)",
)
_FORMULA_TRIGGER_PREFIXES: Final[tuple[str, ...]] = ("=", "+", "-", "@")
_ANCHORED_CELL_RE: Final[re.Pattern[str]] = re.compile(r"^\$?([A-Za-z]+)\$?([0-9]+)$")


def _neutralize_pivot_header(text: str) -> str:
    """Prefix formula-triggering header text with a single quote so Excel treats it as literal text."""
    if text.lstrip().startswith(_FORMULA_TRIGGER_PREFIXES):
        return f"'{text}"
    return text


def _strip_cell_anchors(cell_ref: str) -> str:
    """Strip valid Excel ``$`` column/row anchors from a single cell reference."""
    match = _ANCHORED_CELL_RE.fullmatch(cell_ref)
    if match:
        return f"{match.group(1)}{match.group(2)}"
    return cell_ref


def _normalize_data_range(data_range: str) -> str:
    """Strip optional sheet prefixes and ``$`` anchors before range parsing."""
    raw = data_range.strip()
    if "!" in raw:
        _, raw = raw.rsplit("!", 1)
        raw = raw.strip()
    if ":" not in raw:
        raise ValidationError("Data range must be in format 'A1:B2'")
    start_part, end_part = raw.split(":", 1)
    return f"{_strip_cell_anchors(start_part.strip())}:{_strip_cell_anchors(end_part.strip())}"


def _clean_field_name(field: str) -> str:
    text = str(field).strip()
    lower = text.lower()
    for suffix in _AGG_SUFFIXES:
        if lower.endswith(suffix):
            return text[: -len(suffix)]
    return text


def _key_token(value: Any) -> tuple[bool, Any]:
    if value is None:
        return (False, "")
    return (isinstance(value, bool), value)


def _sort_key(value: Any) -> tuple[int, Any]:
    if value is None or value == "":
        return (0, "")
    if isinstance(value, bool):
        return (1, int(value))
    if isinstance(value, int | float):
        return (2, float(value))
    return (3, str(value).lower())


def _make_pivot_sheet_name(sheet_name: str) -> str:
    return f"{sheet_name[:25]}_pivot"


def _distinct_field_values(
    data: list[dict[str, Any]], fields: list[str]
) -> dict[str, list[Any]]:
    distinct: dict[str, list[Any]] = {}
    for field in fields:
        by_token: dict[tuple[bool, Any], Any] = {}
        for record in data:
            raw = record.get(field)
            norm_val = "" if raw is None else raw
            tok = _key_token(norm_val)
            if tok not in by_token:
                by_token[tok] = norm_val
        distinct[field] = sorted(by_token.values(), key=_sort_key)
    return distinct


def _format_criteria_literal(value: Any) -> str:
    """Format a Python scalar as an Excel formula criteria expression."""
    if value is None or value == "":
        return '""'
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int | float):
        return str(value)
    if isinstance(value, datetime):
        date_expr = f"DATE({value.year}, {value.month}, {value.day})"
        if value.hour or value.minute or value.second:
            return f"{date_expr}+TIME({value.hour}, {value.minute}, {value.second})"
        return date_expr
    if isinstance(value, date):
        return f"DATE({value.year}, {value.month}, {value.day})"
    escaped = str(value).replace('"', '""')
    return f'"{escaped}"'


def _deduplicate_headers(headers: list[str]) -> list[str]:
    """Ensure every Excel ``<tableColumn>`` header is non-empty and case-insensitively unique."""
    seen: set[str] = set()
    unique: list[str] = []
    for idx, raw_header in enumerate(headers, start=1):
        base = raw_header.strip() or f"Column_{idx}"
        candidate = base
        suffix = 2
        while candidate.lower() in seen:
            candidate = f"{base} {suffix}"
            suffix += 1
        seen.add(candidate.lower())
        unique.append(candidate)
    return unique
