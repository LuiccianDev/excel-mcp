"""Pivot table generation with single-pass grouping and strict bounds."""

from __future__ import annotations

from collections import defaultdict
from itertools import chain
import math
from typing import Any, Final
import uuid

from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.core._io import atomic_save, resolve_sheet, workbook_session
from excel_mcp.core.data import SheetData
from excel_mcp.exceptions.exception_core import (
    PivotError,
    SheetNotFoundError,
    ValidationError,
)
from excel_mcp.utils.cell_utils import assert_range_cell_limit, parse_cell_range

MAX_PIVOT_ROW_COMBOS: Final[int] = 50_000
MAX_PIVOT_COL_COMBOS: Final[int] = 1_000
MAX_PIVOT_CELLS: Final[int] = 250_000
VALID_AGG_FUNCS: Final[frozenset[str]] = frozenset(
    {"sum", "average", "count", "min", "max"}
)
_AGG_SUFFIXES: Final[tuple[str, ...]] = (
    " (sum)",
    " (average)",
    " (count)",
    " (min)",
    " (max)",
)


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


class _RunningStats:
    """Fixed-size running accumulator for streaming pivot aggregation."""

    __slots__ = ("count", "total", "min_val", "max_val")

    def __init__(self) -> None:
        self.count: int = 0
        self.total: float = 0.0
        self.min_val: float = 0.0
        self.max_val: float = 0.0

    def add(self, value: float) -> None:
        if self.count == 0:
            self.count = 1
            self.total = value
            self.min_val = value
            self.max_val = value
            return
        self.count += 1
        self.total += value
        if value < self.min_val:
            self.min_val = value
        if value > self.max_val:
            self.max_val = value


_BucketKey = tuple[tuple[tuple[bool, Any], ...], tuple[tuple[bool, Any], ...]]


def _finalize_aggregate(stats: _RunningStats | None, agg_func: str) -> float:
    if stats is None or stats.count == 0:
        return 0.0
    func = agg_func.lower()
    if func == "average":
        return float(stats.total / stats.count)
    if func == "count":
        return float(stats.count)
    if func == "min":
        return float(stats.min_val)
    if func == "max":
        return float(stats.max_val)
    return float(stats.total)


def _convert_sheetdata_to_dicts(sheet_data: SheetData) -> list[dict[str, Any]]:
    """Convert SheetData (list of lists) into row dictionaries keyed by header row."""
    if not sheet_data:
        return []

    headers = [
        str(h) if h is not None else f"Column_{i}" for i, h in enumerate(sheet_data[0])
    ]
    result: list[dict[str, Any]] = []
    for row in sheet_data[1:]:
        record: dict[str, Any] = {}
        for i, value in enumerate(row):
            if i < len(headers):
                record[headers[i]] = value
        result.append(record)
    return result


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


def _get_combinations(
    field_values: dict[str, list[Any]], *, max_combos: int = MAX_PIVOT_ROW_COMBOS
) -> list[dict[str, Any]]:
    """Expand bounded Cartesian combinations of field values."""
    if not field_values:
        return [{}]
    sizes = [len(vals) for vals in field_values.values()]
    total_combos = math.prod(sizes)
    if total_combos > max_combos:
        raise PivotError(
            f"Pivot combination count ({total_combos}) exceeds maximum allowed ({max_combos})."
        )
    result: list[dict[str, Any]] = [{}]
    for field, values in list(field_values.items()):
        sorted_vals = sorted(values, key=_sort_key)
        next_result: list[dict[str, Any]] = []
        for combo in result:
            for value in sorted_vals:
                new_combo = combo.copy()
                new_combo[field] = value
                next_result.append(new_combo)
        result = next_result
    return result


def _filter_data(
    data: list[dict[str, Any]],
    row_filters: dict[str, Any],
    col_filters: dict[str, Any],
) -> list[dict[str, Any]]:
    """Filter data rows matching row and column field values."""
    result: list[dict[str, Any]] = []
    for record in data:
        if all(
            _key_token(record.get(f)) == _key_token(v) for f, v in row_filters.items()
        ) and all(
            _key_token(record.get(f)) == _key_token(v) for f, v in col_filters.items()
        ):
            result.append(record)
    return result


def _aggregate_numeric(nums: list[int | float], agg_func: str) -> float:
    if not nums:
        return 0.0
    func = agg_func.lower()
    if func == "average":
        return float(sum(nums) / len(nums))
    if func == "count":
        return float(len(nums))
    if func == "min":
        return float(min(nums))
    if func == "max":
        return float(max(nums))
    return float(sum(nums))


def _aggregate_values(data: list[dict[str, Any]], field: str, agg_func: str) -> float:
    """Aggregate numeric values (excluding booleans) using the requested function."""
    nums = [
        record[field]
        for record in data
        if field in record
        and isinstance(record[field], int | float)
        and not isinstance(record[field], bool)
    ]
    return _aggregate_numeric(nums, agg_func)


def _stream_pivot_data(
    ws: Worksheet,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
    rows: list[str],
    values: list[str],
    columns: list[str] | None,
) -> tuple[
    list[str],
    list[str],
    list[str],
    list[dict[str, Any]],
    list[dict[str, Any]],
    dict[_BucketKey, list[_RunningStats]],
]:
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

    row_iter = (
        row
        for row in ws.iter_rows(
            min_row=start_row,
            max_row=eff_end_row,
            min_col=start_col,
            max_col=eff_end_col,
            values_only=True,
        )
        if any(v is not None for v in row)
    )
    header_row = next(row_iter, None)
    if header_row is None:
        raise PivotError("No data found in range")
    first_data_row = next(row_iter, None)
    if first_data_row is None:
        raise PivotError("No data found after converting to dictionary format")

    header_to_col_idx: dict[str, int] = {}
    for col_idx, raw_header in enumerate(header_row):
        header_name = str(raw_header) if raw_header is not None else f"Column_{col_idx}"
        header_to_col_idx[header_name] = col_idx

    field_lookup = {_clean_field_name(k).lower(): k for k in header_to_col_idx}
    cleaned_rows = _resolve_field_list(rows, field_lookup, "row")
    cleaned_values = _resolve_field_list(values, field_lookup, "value")
    cleaned_columns = (
        _resolve_field_list(columns, field_lookup, "column") if columns else []
    )

    row_indices = [header_to_col_idx[f] for f in cleaned_rows]
    col_indices = [header_to_col_idx[f] for f in cleaned_columns]
    val_indices = [header_to_col_idx[f] for f in cleaned_values]
    row_tokens: list[dict[tuple[bool, Any], Any]] = [{} for _ in cleaned_rows]
    col_tokens: list[dict[tuple[bool, Any], Any]] = [{} for _ in cleaned_columns]
    num_values = len(val_indices)
    buckets: dict[_BucketKey, list[_RunningStats]] = defaultdict(
        lambda: [_RunningStats() for _ in range(num_values)]
    )

    for row in chain((first_data_row,), row_iter):
        row_len = len(row)
        r_key_list: list[tuple[bool, Any]] = []
        for idx, col_idx in enumerate(row_indices):
            raw = row[col_idx] if col_idx < row_len else None
            norm_val = "" if raw is None else raw
            tok = _key_token(norm_val)
            if tok not in row_tokens[idx]:
                row_tokens[idx][tok] = norm_val
            r_key_list.append(tok)

        c_key_list: list[tuple[bool, Any]] = []
        for idx, col_idx in enumerate(col_indices):
            raw = row[col_idx] if col_idx < row_len else None
            norm_val = "" if raw is None else raw
            tok = _key_token(norm_val)
            if tok not in col_tokens[idx]:
                col_tokens[idx][tok] = norm_val
            c_key_list.append(tok)

        bucket = buckets[(tuple(r_key_list), tuple(c_key_list))]
        for v_idx, col_idx in enumerate(val_indices):
            val = row[col_idx] if col_idx < row_len else None
            if isinstance(val, int | float) and not isinstance(val, bool):
                bucket[v_idx].add(float(val))

    row_combos = _get_combinations(
        {
            field: sorted(by_token.values(), key=_sort_key)
            for field, by_token in zip(cleaned_rows, row_tokens, strict=True)
        },
        max_combos=MAX_PIVOT_ROW_COMBOS,
    )
    col_combos = (
        _get_combinations(
            {
                field: sorted(by_token.values(), key=_sort_key)
                for field, by_token in zip(cleaned_columns, col_tokens, strict=True)
            },
            max_combos=MAX_PIVOT_COL_COMBOS,
        )
        if cleaned_columns
        else [{}]
    )
    return (
        cleaned_rows,
        cleaned_columns,
        cleaned_values,
        row_combos,
        col_combos,
        buckets,
    )


def _write_pivot_sheet(
    wb: Any,
    pivot_sheet_name: str,
    row_fields: list[str],
    col_fields: list[str],
    value_fields: list[str],
    row_combos: list[dict[str, Any]],
    col_combos: list[dict[str, Any]],
    buckets: dict[_BucketKey, list[_RunningStats]],
    agg_func: str,
) -> None:
    col_headers: list[tuple[tuple[tuple[bool, Any], ...], int, str]] = []
    if col_fields:
        for combo in col_combos:
            prefix = " | ".join(str(combo[c]) for c in col_fields)
            c_key = tuple(_key_token(combo[cf]) for cf in col_fields)
            for vf_idx, vf in enumerate(value_fields):
                col_headers.append((c_key, vf_idx, f"{prefix} | {vf} ({agg_func})"))
    else:
        for vf_idx, vf in enumerate(value_fields):
            col_headers.append(((), vf_idx, f"{vf} ({agg_func})"))

    total_rows = len(row_combos) + 1
    total_cols = len(row_fields) + len(col_headers)
    if total_rows * total_cols > MAX_PIVOT_CELLS:
        raise PivotError(
            f"Pivot output ({total_rows * total_cols} cells) exceeds maximum allowed ({MAX_PIVOT_CELLS})."
        )

    if pivot_sheet_name in wb.sheetnames:
        wb.remove(wb[pivot_sheet_name])
    pivot_ws = wb.create_sheet(pivot_sheet_name)

    bold_font = Font(bold=True)
    header_titles = [*row_fields, *(hdr for _, _, hdr in col_headers)]
    for col_idx, text in enumerate(header_titles, start=1):
        cell = pivot_ws.cell(row=1, column=col_idx, value=text)
        cell.font = bold_font

    for row_offset, r_combo in enumerate(row_combos, start=2):
        for col_offset, rf in enumerate(row_fields, start=1):
            pivot_ws.cell(row=row_offset, column=col_offset, value=r_combo[rf])
        r_key = tuple(_key_token(r_combo[rf]) for rf in row_fields)
        out_col = len(row_fields) + 1
        for c_key, vf_idx, _ in col_headers:
            bucket = buckets.get((r_key, c_key))
            stats = bucket[vf_idx] if bucket is not None else None
            pivot_ws.cell(
                row=row_offset,
                column=out_col,
                value=_finalize_aggregate(stats, agg_func),
            )
            out_col += 1

    pivot_range = f"A1:{get_column_letter(total_cols)}{total_rows}"
    pivot_table = Table(
        displayName=f"PivotTable_{uuid.uuid4().hex[:8]}", ref=pivot_range
    )
    pivot_table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=True,
    )
    pivot_ws.add_table(pivot_table)


def create_pivot_table(
    filename: str,
    sheet_name: str,
    data_range: str,
    rows: list[str],
    values: list[str],
    columns: list[str] | None = None,
    agg_func: str = "sum",
) -> dict[str, Any]:
    """Create a pivot summary worksheet in a single workbook session."""
    try:
        if not rows or not values:
            raise ValidationError("Both 'rows' and 'values' must be non-empty.")
        if agg_func.lower() not in VALID_AGG_FUNCS:
            raise ValidationError(
                f"Invalid aggregation function. Must be one of: {', '.join(sorted(VALID_AGG_FUNCS))}"
            )
        if ":" not in data_range:
            raise ValidationError("Data range must be in format 'A1:B2'")
        try:
            start_row, start_col, end_row, end_col = parse_cell_range(data_range)
        except ValueError as exc:
            raise ValidationError(f"Invalid data range format: {exc}") from exc
        if end_row is None or end_col is None:
            raise ValidationError("Invalid data range format: missing end coordinates")

        data_range_str = (
            f"{get_column_letter(start_col)}{start_row}"
            f":{get_column_letter(end_col)}{end_row}"
        )

        with workbook_session(filename, mode="edit", save=False) as wb:
            try:
                ws = resolve_sheet(wb, sheet_name)
            except SheetNotFoundError as exc:
                raise ValidationError(f"Sheet '{sheet_name}' not found") from exc
            (
                cleaned_rows,
                cleaned_columns,
                cleaned_values,
                row_combos,
                col_combos,
                buckets,
            ) = _stream_pivot_data(
                ws,
                start_row,
                start_col,
                end_row,
                end_col,
                rows,
                values,
                columns,
            )
            pivot_sheet_name = _make_pivot_sheet_name(sheet_name)
            _write_pivot_sheet(
                wb,
                pivot_sheet_name,
                cleaned_rows,
                cleaned_columns,
                cleaned_values,
                row_combos,
                col_combos,
                buckets,
                agg_func,
            )
            atomic_save(wb, filename)

        return {
            "status": "success",
            "message": "Summary table created successfully",
            "details": {
                "source_range": data_range_str,
                "pivot_sheet": pivot_sheet_name,
                "rows": cleaned_rows,
                "columns": cleaned_columns,
                "values": cleaned_values,
                "aggregation": agg_func,
            },
        }
    except (ValidationError, PivotError) as exc:
        return {
            "status": "error",
            "error": str(exc),
            "message": "Failed to create pivot table",
        }
    except Exception as exc:
        raise PivotError(str(exc)) from exc
