"""Validation helpers for native Excel Table creation and header sanitization."""

from __future__ import annotations

import re
from typing import Any, Final

from openpyxl.utils.cell import (
    column_index_from_string,
    get_column_letter,
    range_boundaries,
)

from excel_mcp.exceptions.exception_core import ValidationError

VALID_TABLE_NAME_PATTERN = re.compile(r"^[A-Za-z_][A-Za-z0-9_.]*$")
_A1_CELL_REF_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"^([A-Za-z]{1,3})([1-9][0-9]*)$"
)
_R1C1_CELL_REF_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"^(?:[RrCc]|[Rr]\d*[Cc]\d*)$"
)
MAX_TABLE_NAME_LENGTH: Final[int] = 255
MAX_EXCEL_ROWS: Final[int] = 1_048_576
MAX_EXCEL_COLS: Final[int] = 16_384


def _is_cell_reference_name(name: str) -> bool:
    """Return True if name collides with an Excel A1 or R1C1 cell reference."""
    if _R1C1_CELL_REF_PATTERN.match(name):
        return True
    match = _A1_CELL_REF_PATTERN.match(name)
    if match is None:
        return False
    col_str, row_str = match.groups()
    col_idx = column_index_from_string(col_str.upper())
    row_idx = int(row_str)
    return col_idx <= MAX_EXCEL_COLS and row_idx <= MAX_EXCEL_ROWS


def _validate_table_name(table_name: str, existing_names_lower: set[str]) -> str:
    """Validate and normalize an OOXML Excel table name."""
    cleaned = table_name.strip()
    if len(cleaned) > MAX_TABLE_NAME_LENGTH:
        raise ValidationError(
            f"Table name '{cleaned}' exceeds Excel's {MAX_TABLE_NAME_LENGTH}-character limit."
        )
    if not VALID_TABLE_NAME_PATTERN.match(cleaned):
        raise ValidationError(
            f"Invalid table name '{cleaned}'. Names must start with a letter or underscore and contain only alphanumeric characters, underscores, or periods."
        )
    if _is_cell_reference_name(cleaned):
        raise ValidationError(
            f"Invalid table name '{cleaned}'. Table names cannot resemble Excel A1 or R1C1 cell references."
        )
    if cleaned.lower() in existing_names_lower:
        raise ValidationError(f"Table name '{cleaned}' already exists in workbook.")
    return cleaned


def _parse_ref_bounds(ref: str) -> tuple[int, int, int, int] | None:
    """Parse an A1 range reference into concrete 1-based bounds."""
    cleaned = ref.rsplit("!", 1)[-1].strip()
    if not cleaned:
        return None
    try:
        min_col, min_row, max_col, max_row = range_boundaries(cleaned)
    except ValueError:
        return None
    return (
        min_col if min_col is not None else 1,
        min_row if min_row is not None else 1,
        max_col if max_col is not None else MAX_EXCEL_COLS,
        max_row if max_row is not None else MAX_EXCEL_ROWS,
    )


def _ranges_overlap(
    bounds_a: tuple[int, int, int, int],
    bounds_b: tuple[int, int, int, int],
) -> bool:
    """Return True if two inclusive (min_col, min_row, max_col, max_row) bounds intersect."""
    a_min_col, a_min_row, a_max_col, a_max_row = bounds_a
    b_min_col, b_min_row, b_max_col, b_max_row = bounds_b
    return not (
        a_max_col < b_min_col
        or b_max_col < a_min_col
        or a_max_row < b_min_row
        or b_max_row < a_min_row
    )


def _validate_table_overlaps(
    ws: Any,
    new_bounds: tuple[int, int, int, int],
    norm_range: str,
) -> None:
    """Reject table ranges that overlap existing tables, merged cells, or autofilters."""
    for existing_table in ws.tables.values():
        existing_ref = getattr(existing_table, "ref", None)
        if not existing_ref:
            continue
        existing_bounds = _parse_ref_bounds(str(existing_ref))
        if existing_bounds is not None and _ranges_overlap(new_bounds, existing_bounds):
            existing_name = getattr(existing_table, "name", None) or getattr(
                existing_table, "displayName", "unknown"
            )
            raise ValidationError(
                f"Table range '{norm_range}' overlaps existing table '{existing_name}' ({existing_ref})."
            )

    for merged_range in ws.merged_cells.ranges:
        merged_bounds = (
            merged_range.min_col,
            merged_range.min_row,
            merged_range.max_col,
            merged_range.max_row,
        )
        if _ranges_overlap(new_bounds, merged_bounds):
            raise ValidationError(
                f"Table range '{norm_range}' overlaps merged cell range '{merged_range}'."
            )

    auto_filter = getattr(ws, "auto_filter", None)
    auto_filter_ref = getattr(auto_filter, "ref", None) if auto_filter else None
    if auto_filter_ref:
        af_bounds = _parse_ref_bounds(str(auto_filter_ref))
        if af_bounds is not None and _ranges_overlap(new_bounds, af_bounds):
            raise ValidationError(
                f"Table range '{norm_range}' overlaps existing worksheet autofilter '{auto_filter_ref}'."
            )


def _validate_table_headers(
    ws: Any,
    min_col: int,
    max_col: int,
    min_row: int,
) -> None:
    """Ensure every table header cell is a unique, non-empty, non-formula text string."""
    seen_headers: set[str] = set()
    for col in range(min_col, max_col + 1):
        cell = ws.cell(row=min_row, column=col)
        coord = f"{get_column_letter(col)}{min_row}"
        val = cell.value
        if val is None:
            raise ValidationError(
                f"Table header at {coord} cannot be blank; every column must have a unique text header."
            )
        if getattr(cell, "data_type", None) == "f":
            raise ValidationError(
                f"Table header at {coord} cannot be a formula ('{val}')."
            )
        if not isinstance(val, str):
            raise ValidationError(
                f"Table header at {coord} must be a non-empty text string, got {type(val).__name__} ({val!r})."
            )
        stripped = val.strip()
        if not stripped:
            raise ValidationError(
                f"Table header at {coord} cannot be blank; every column must have a unique text header."
            )
        if stripped.startswith("="):
            raise ValidationError(
                f"Table header at {coord} cannot be a formula ('{stripped}')."
            )
        normalized = stripped.lower()
        if normalized in seen_headers:
            raise ValidationError(
                f"Duplicate table header '{stripped}' (case-insensitive) at {coord}."
            )
        seen_headers.add(normalized)
