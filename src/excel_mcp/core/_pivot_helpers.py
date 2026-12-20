"""Pure normalization, escaping, and key helpers for dynamic summary tables."""

from __future__ import annotations

from datetime import date, datetime
import re
from typing import Any, Final

from excel_mcp.exceptions.exception_core import PivotError, ValidationError
from excel_mcp.utils.cell_utils import assert_range_cell_limit, get_column_letter
from excel_mcp.utils.limits import MAX_PIVOT_CELLS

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


def _resolve_field_list(
    fields: list[str],
    field_lookup: dict[str, str],
    field_type: str,
) -> list[str]:
    resolved: list[str] = []
    for field in fields:
        cleaned = _clean_field_name(field)
        canonical = field_lookup.get(cleaned.lower())
        if canonical is None:
            available = ", ".join(sorted(field_lookup.keys()))
            raise ValidationError(
                f"Invalid {field_type} field '{field}'. Available fields: {available}"
            )
        resolved.append(canonical)
    return resolved


def _scan_pivot_source_stream(
    ws: Any,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
    rows: list[str],
    values: list[str],
    columns: list[str] | None,
) -> tuple[
    int,
    int,
    dict[str, str],
    list[str],
    list[str],
    list[str],
    dict[str, list[Any]],
    dict[str, list[Any]],
]:
    """Scan pivot source range in one streaming pass without materializing row dicts."""
    ws_max_row = ws.max_row or 0
    ws_max_col = ws.max_column or 0
    if ws_max_row <= 0 or ws_max_col <= 0:
        raise PivotError("No data found in range")
    eff_end_row = min(end_row, ws_max_row)
    eff_end_col = min(end_col, ws_max_col)
    if eff_end_row < start_row or eff_end_col < start_col:
        raise PivotError("No data found in range")
    assert_range_cell_limit(
        start_row,
        start_col,
        eff_end_row,
        eff_end_col,
        MAX_PIVOT_CELLS,
        PivotError,
        label="pivot source",
    )

    header_row: int | None = None
    last_data_row = start_row
    data_rows_seen = 0
    field_col_letters: dict[str, str] = {}
    cleaned_rows: list[str] = []
    cleaned_values: list[str] = []
    cleaned_columns: list[str] = []
    row_distinct_tokens: dict[str, dict[tuple[bool, Any], Any]] = {}
    col_distinct_tokens: dict[str, dict[tuple[bool, Any], Any]] = {}
    tracked: list[tuple[int, dict[tuple[bool, Any], Any]]] = []

    for row_idx, row in enumerate(
        ws.iter_rows(
            min_row=start_row,
            max_row=eff_end_row,
            min_col=start_col,
            max_col=eff_end_col,
            values_only=True,
        ),
        start=start_row,
    ):
        if not any(v is not None for v in row):
            continue
        if header_row is None:
            header_row = row_idx
            headers = [
                str(h) if h is not None else f"Column_{i}" for i, h in enumerate(row)
            ]
            field_col_letters = {
                header: get_column_letter(start_col + idx)
                for idx, header in enumerate(headers)
            }
            field_index: dict[str, int] = {}
            field_lookup: dict[str, str] = {}
            for idx, header in enumerate(headers):
                if header not in field_index:
                    field_index[header] = idx
                cleaned_key = _clean_field_name(header).lower()
                if cleaned_key not in field_lookup:
                    field_lookup[cleaned_key] = header
            cleaned_rows = _resolve_field_list(rows, field_lookup, "row")
            cleaned_values = _resolve_field_list(values, field_lookup, "value")
            cleaned_columns = (
                _resolve_field_list(columns, field_lookup, "column") if columns else []
            )
            row_distinct_tokens = {f: {} for f in cleaned_rows}
            col_distinct_tokens = {f: {} for f in cleaned_columns}
            tracked = [
                (field_index[f], row_distinct_tokens[f]) for f in cleaned_rows
            ] + [(field_index[f], col_distinct_tokens[f]) for f in cleaned_columns]
            continue

        data_rows_seen += 1
        last_data_row = row_idx
        row_len = len(row)
        for col_idx, by_token in tracked:
            raw = row[col_idx] if col_idx < row_len else None
            norm_val = "" if raw is None else raw
            tok = _key_token(norm_val)
            if tok not in by_token:
                by_token[tok] = norm_val

    if header_row is None:
        raise PivotError("No data found in range")
    if data_rows_seen == 0:
        raise PivotError("No data found after converting to dictionary format")

    row_distinct = {
        f: sorted(row_distinct_tokens[f].values(), key=_sort_key) for f in cleaned_rows
    }
    col_distinct = {
        f: sorted(col_distinct_tokens[f].values(), key=_sort_key)
        for f in cleaned_columns
    }
    return (
        header_row + 1,
        last_data_row,
        field_col_letters,
        cleaned_rows,
        cleaned_columns,
        cleaned_values,
        row_distinct,
        col_distinct,
    )
