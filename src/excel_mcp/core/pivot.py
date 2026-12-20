"""Dynamic formula-backed summary table generation with strict bounds.

Generates summary tables on a dedicated ``<sheet>_pivot`` worksheet using live
Excel aggregation formulas (``SUMIFS``, ``COUNTIFS``, ``AVERAGEIFS``,
``_xlfn.MINIFS``, ``_xlfn.MAXIFS``) rather than native OOXML PivotCaches.
"""

from __future__ import annotations

from datetime import date, datetime
import math
import re
from typing import Any, Final, Literal
import uuid

from openpyxl.styles import Font
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.core._io import atomic_save, resolve_sheet, workbook_session
from excel_mcp.core.calculations import FormulaSecurityError, assert_safe_cell_value
from excel_mcp.core.data import SheetData
from excel_mcp.exceptions.exception_core import (
    PivotError,
    SheetNotFoundError,
    ValidationError,
)
from excel_mcp.utils.cell_utils import assert_range_cell_limit, parse_cell_range
from excel_mcp.utils.limits import MAX_PIVOT_CELLS, validate_pivot_budget

MAX_PIVOT_ROW_COMBOS: Final[int] = 50_000
MAX_PIVOT_COL_COMBOS: Final[int] = 1_000
AggFunc = Literal["sum", "average", "count", "min", "max"]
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
_FORMULA_TRIGGER_PREFIXES: Final[tuple[str, ...]] = ("=", "+", "-", "@")


def _neutralize_pivot_header(text: str) -> str:
    """Prefix formula-triggering header text with a single quote so Excel treats it as literal text."""
    if text.lstrip().startswith(_FORMULA_TRIGGER_PREFIXES):
        return f"'{text}"
    return text


_ANCHORED_CELL_RE: Final[re.Pattern[str]] = re.compile(r"^\$?([A-Za-z]+)\$?([0-9]+)$")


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


def _read_range_from_sheet_with_bounds(
    ws: Worksheet, start_row: int, start_col: int, end_row: int, end_col: int
) -> tuple[SheetData, int, int]:
    ws_max_row = ws.max_row or 0
    ws_max_col = ws.max_column or 0
    if ws_max_row <= 0 or ws_max_col <= 0:
        return [], start_row + 1, start_row
    eff_end_row = min(end_row, ws_max_row)
    eff_end_col = min(end_col, ws_max_col)
    if eff_end_row < start_row or eff_end_col < start_col:
        return [], start_row + 1, start_row
    assert_range_cell_limit(
        start_row,
        start_col,
        eff_end_row,
        eff_end_col,
        MAX_PIVOT_CELLS,
        PivotError,
        label="pivot source",
    )
    rows: SheetData = []
    header_row: int | None = None
    last_data_row: int = start_row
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
        row_data = list(row)
        if any(v is not None for v in row_data):
            if header_row is None:
                header_row = row_idx
            else:
                last_data_row = row_idx
            rows.append(row_data)
    data_start_row = (header_row + 1) if header_row is not None else start_row + 1
    return rows, data_start_row, last_data_row


def _read_range_from_sheet(
    ws: Worksheet, start_row: int, start_col: int, end_row: int, end_col: int
) -> SheetData:
    rows, _, _ = _read_range_from_sheet_with_bounds(
        ws, start_row, start_col, end_row, end_col
    )
    return rows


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
    """Aggregate values using the requested function.

    For ``count``, counts all non-empty values (including text and booleans).
    For numeric aggregations, filters to ``int | float`` excluding booleans.
    """
    if agg_func.lower() == "count":
        non_empty = [
            record[field]
            for record in data
            if field in record and record[field] is not None and record[field] != ""
        ]
        return float(len(non_empty))
    nums = [
        record[field]
        for record in data
        if field in record
        and isinstance(record[field], int | float)
        and not isinstance(record[field], bool)
    ]
    return _aggregate_numeric(nums, agg_func)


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


def _build_aggregation_formula(
    *,
    quoted_sheet: str,
    data_start_row: int,
    data_end_row: int,
    field_col_letters: dict[str, str],
    row_fields: list[str],
    col_fields: list[str],
    row_combo: dict[str, Any],
    col_combo: dict[str, Any],
    value_field: str,
    agg_func: str,
    out_row: int,
) -> str:
    """Build a dynamic Excel aggregation formula referencing absolute source ranges."""

    def _col_range(field: str) -> str:
        col_letter = field_col_letters[field]
        return f"{quoted_sheet}!${col_letter}${data_start_row}:${col_letter}${data_end_row}"

    criteria_parts: list[str] = []
    for col_offset, rf in enumerate(row_fields, start=1):
        src_range = _col_range(rf)
        row_val = row_combo[rf]
        if row_val is None or row_val == "":
            criteria_expr = '""'
        else:
            criteria_expr = f"${get_column_letter(col_offset)}{out_row}"
        criteria_parts.append(f"{src_range}, {criteria_expr}")

    for cf in col_fields:
        src_range = _col_range(cf)
        criteria_expr = _format_criteria_literal(col_combo[cf])
        criteria_parts.append(f"{src_range}, {criteria_expr}")

    criteria_args = ", ".join(criteria_parts)
    value_range = _col_range(value_field)
    func = agg_func.lower()

    if func == "sum":
        return f"=SUMIFS({value_range}, {criteria_args})"
    if func == "count":
        return f'=COUNTIFS({criteria_args}, {value_range}, "<>")'

    non_empty_guard = f'COUNTIFS({criteria_args}, {value_range}, "<>")=0'
    if func == "average":
        return f'=IF({non_empty_guard}, "", AVERAGEIFS({value_range}, {criteria_args}))'
    if func == "min":
        return (
            f'=IF({non_empty_guard}, "", _xlfn.MINIFS({value_range}, {criteria_args}))'
        )
    if func == "max":
        return (
            f'=IF({non_empty_guard}, "", _xlfn.MAXIFS({value_range}, {criteria_args}))'
        )
    return f"=SUMIFS({value_range}, {criteria_args})"


def _write_pivot_sheet(
    wb: Any,
    pivot_sheet_name: str,
    source_sheet_name: str,
    data_start_row: int,
    data_end_row: int,
    field_col_letters: dict[str, str],
    row_fields: list[str],
    col_fields: list[str],
    value_fields: list[str],
    row_combos: list[dict[str, Any]],
    col_combos: list[dict[str, Any]],
    agg_func: str,
) -> None:
    total_rows, total_cols = validate_pivot_budget(
        len(row_combos),
        len(col_combos),
        len(row_fields),
        len(col_fields),
        len(value_fields),
        max_cells=MAX_PIVOT_CELLS,
        error_cls=PivotError,
    )

    col_headers: list[tuple[dict[str, Any], str, str]] = []
    if col_fields:
        for combo in col_combos:
            prefix = " | ".join(str(combo[c]) for c in col_fields)
            for vf in value_fields:
                col_headers.append((combo, vf, f"{prefix} | {vf} ({agg_func})"))
    else:
        for vf in value_fields:
            col_headers.append(({}, vf, f"{vf} ({agg_func})"))

    total_rows = len(row_combos) + 1
    total_cols = len(row_fields) + len(col_headers)
    if total_rows * total_cols > MAX_PIVOT_CELLS:
        raise PivotError(
            f"Pivot output ({total_rows * total_cols} cells) exceeds maximum allowed ({MAX_PIVOT_CELLS})."
        )

    header_titles = [*row_fields, *(hdr for _, _, hdr in col_headers)]
    for col_combo in col_combos:
        for cf in col_fields:
            assert_safe_cell_value(col_combo[cf], f"in pivot column key '{cf}'")

    safe_headers: list[str] = []
    for col_idx, text in enumerate(header_titles, start=1):
        assert_safe_cell_value(text, f"in pivot header column {col_idx}")
        neutralized = _neutralize_pivot_header(text)
        assert_safe_cell_value(neutralized, f"in pivot header column {col_idx}")
        safe_headers.append(neutralized)

    for row_offset, r_combo in enumerate(row_combos, start=2):
        for col_offset, rf in enumerate(row_fields, start=1):
            assert_safe_cell_value(
                r_combo[rf], f"in pivot row {row_offset}, col {col_offset}"
            )
    if pivot_sheet_name in wb.sheetnames:
        wb.remove(wb[pivot_sheet_name])
    pivot_ws = wb.create_sheet(pivot_sheet_name)

    bold_font = Font(bold=True)
    raw_header_titles = [*row_fields, *(hdr for _, _, hdr in col_headers)]
    deduped_headers = _deduplicate_headers(raw_header_titles)
    safe_headers = []
    for col_idx, text in enumerate(deduped_headers, start=1):
        assert_safe_cell_value(text, f"in pivot header column {col_idx}")
        neutralized = _neutralize_pivot_header(text)
        assert_safe_cell_value(neutralized, f"in pivot header column {col_idx}")
        safe_headers.append(neutralized)
    for col_idx, text in enumerate(safe_headers, start=1):
        cell = pivot_ws.cell(row=1, column=col_idx, value=text)
        cell.font = bold_font

    quoted_sheet = quote_sheetname(source_sheet_name)
    for row_offset, r_combo in enumerate(row_combos, start=2):
        for col_offset, rf in enumerate(row_fields, start=1):
            pivot_ws.cell(row=row_offset, column=col_offset, value=r_combo[rf])
        out_col = len(row_fields) + 1
        for c_combo, vf, _ in col_headers:
            formula = _build_aggregation_formula(
                quoted_sheet=quoted_sheet,
                data_start_row=data_start_row,
                data_end_row=data_end_row,
                field_col_letters=field_col_letters,
                row_fields=row_fields,
                col_fields=col_fields,
                row_combo=r_combo,
                col_combo=c_combo,
                value_field=vf,
                agg_func=agg_func,
                out_row=row_offset,
            )
            pivot_ws.cell(row=row_offset, column=out_col, value=formula)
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
    """Create a dynamic formula-backed summary table in a single workbook session.

    Writes an Excel ``Table`` on ``<sheet>_pivot`` populated with dynamic
    ``SUMIFS`` / ``COUNTIFS`` / ``AVERAGEIFS`` / ``_xlfn.MINIFS`` /
    ``_xlfn.MAXIFS`` formulas rather than a native OOXML PivotCache.
    """
    try:
        if not rows or not values:
            raise ValidationError("Both 'rows' and 'values' must be non-empty.")
        agg_norm = agg_func.lower()
        if agg_norm not in VALID_AGG_FUNCS:
            raise ValidationError(
                f"Invalid aggregation function. Must be one of: {', '.join(sorted(VALID_AGG_FUNCS))}"
            )
        normalized_range = _normalize_data_range(data_range)
        try:
            start_row, start_col, end_row, end_col = parse_cell_range(normalized_range)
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
            sheet_data, data_start_row, data_end_row = (
                _read_range_from_sheet_with_bounds(
                    ws, start_row, start_col, end_row, end_col
                )
            )
            if not sheet_data:
                raise PivotError("No data found in range")
            data = _convert_sheetdata_to_dicts(sheet_data)
            if not data:
                raise PivotError("No data found after converting to dictionary format")

            headers = [
                str(h) if h is not None else f"Column_{i}"
                for i, h in enumerate(sheet_data[0])
            ]
            field_col_letters = {
                header: get_column_letter(start_col + idx)
                for idx, header in enumerate(headers)
            }

            field_lookup = {_clean_field_name(k).lower(): k for k in data[0].keys()}
            cleaned_rows = _resolve_field_list(rows, field_lookup, "row")
            cleaned_values = _resolve_field_list(values, field_lookup, "value")
            cleaned_columns = (
                _resolve_field_list(columns, field_lookup, "column") if columns else []
            )

            row_combos = _get_combinations(
                _distinct_field_values(data, cleaned_rows),
                max_combos=MAX_PIVOT_ROW_COMBOS,
            )
            col_combos = (
                _get_combinations(
                    _distinct_field_values(data, cleaned_columns),
                    max_combos=MAX_PIVOT_COL_COMBOS,
                )
                if cleaned_columns
                else [{}]
            )
            pivot_sheet_name = _make_pivot_sheet_name(sheet_name)
            _write_pivot_sheet(
                wb,
                pivot_sheet_name,
                ws.title,
                data_start_row,
                data_end_row,
                field_col_letters,
                cleaned_rows,
                cleaned_columns,
                cleaned_values,
                row_combos,
                col_combos,
                agg_norm,
            )
            atomic_save(wb, filename)

        return {
            "status": "success",
            "message": "Summary table created successfully (dynamic formula-backed; not a native OOXML PivotCache)",
            "details": {
                "source_sheet": ws.title,
                "source_range": data_range_str,
                "pivot_sheet": pivot_sheet_name,
                "summary_type": "dynamic_formula_table",
                "formula_backed": True,
                "native_pivot_cache": False,
                "rows": cleaned_rows,
                "columns": cleaned_columns,
                "values": cleaned_values,
                "aggregation": agg_norm,
            },
        }
    except FormulaSecurityError:
        raise
    except (ValidationError, PivotError) as exc:
        return {
            "status": "error",
            "error": str(exc),
            "message": "Failed to create pivot table",
        }
    except Exception as exc:
        raise PivotError(str(exc)) from exc
