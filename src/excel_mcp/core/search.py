"""Search and profiling operations for Excel MCP Server.

Provides cell discovery without full grid extraction and column-level profiling
for fast, token-efficient sheet inspection.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
import logging
from pathlib import Path
import re
from typing import Any, Final

from excel_mcp.core._io import resolve_sheet, workbook_session
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.models.response_models import (
    PaginationMetadata,
    SheetOutline,
    WorkbookOutline,
)
from excel_mcp.utils.cell_utils import get_column_letter
from excel_mcp.utils.pagination import (
    DEFAULT_MAX_CELL_CHARS,
    DEFAULT_PROFILE_COL_LIMIT,
    DEFAULT_SAMPLE_CHARS,
    DEFAULT_SEARCH_LIMIT,
    DEFAULT_SHEET_LIMIT,
    MAX_PROFILE_COL_LIMIT,
    MAX_SEARCH_RESULTS,
    MAX_SHEET_LIMIT,
    build_pagination_metadata,
    truncate_text,
    validate_limit,
    validate_max_chars,
    validate_offset,
)
from excel_mcp.utils.validation_utils import (
    has_nested_quantifier as _has_nested_quantifier,
)

logger = logging.getLogger(__name__)

MAX_REGEX_LENGTH: Final[int] = 256
MAX_SEARCH_CELLS: Final[int] = 500_000
MAX_PROFILE_ROWS: Final[int] = 50_000
MAX_PROFILE_COLUMNS: Final[int] = 500
MAX_PROFILE_CELLS: Final[int] = 500_000


@dataclass
class _ColumnStats:
    non_null: int = 0
    null_count: int = 0
    types: set[str] = field(default_factory=set)
    numeric_min: int | float | None = None
    numeric_max: int | float | None = None
    distinct_samples: set[str] = field(default_factory=set)


def _compile_search_matcher(
    query: str,
    *,
    match_case: bool,
    exact_match: bool,
    use_regex: bool,
) -> tuple[re.Pattern[str] | None, str]:
    """Validate and compile regex or normalized text matcher for find_cells_in_workbook."""
    if not use_regex:
        return None, query if match_case else query.lower()
    if len(query) > MAX_REGEX_LENGTH:
        raise ValidationError(
            f"Regex query exceeds maximum length of {MAX_REGEX_LENGTH} characters."
        )
    if _has_nested_quantifier(query):
        raise ValidationError(
            "Regex query contains nested quantifiers that may cause catastrophic backtracking."
        )
    flags = 0 if match_case else re.IGNORECASE
    try:
        return re.compile(query, flags), ""
    except re.error as exc:
        raise ValidationError(f"Invalid regex pattern: {exc}") from exc


def _cell_matches(
    val_str: str,
    pattern: re.Pattern[str] | None,
    norm_query: str,
    *,
    match_case: bool,
    exact_match: bool,
    use_regex: bool,
) -> bool:
    """Return True if val_str matches the compiled search criteria."""
    if use_regex and pattern:
        return bool(pattern.search(val_str))
    if exact_match:
        return (
            (val_str == norm_query) if match_case else (val_str.lower() == norm_query)
        )
    return (norm_query in val_str) if match_case else (norm_query in val_str.lower())


def find_cells_in_workbook(
    filename: str,
    query: str,
    sheet_name: str | None = None,
    match_case: bool = False,
    exact_match: bool = False,
    use_regex: bool = False,
    max_results: int = DEFAULT_SEARCH_LIMIT,
    offset: int = 0,
    max_cell_chars: int | None = None,
) -> dict[str, Any]:
    """Search for cells containing text or pattern across one or all worksheets.

    Returns matching cell coordinates, sheet name, values, and pagination metadata
    without dumping entire matrices into LLM context.
    """
    validated_limit = validate_limit(
        max_results,
        default=DEFAULT_SEARCH_LIMIT,
        maximum=MAX_SEARCH_RESULTS,
        name="max_results",
    )
    validated_offset = validate_offset(offset)
    validated_chars = validate_max_chars(max_cell_chars, default=DEFAULT_MAX_CELL_CHARS)

    if not query:
        path = Path(filename).resolve()
        if not path.exists():
            raise FileNotFoundError(f"Workbook not found: {path}")
        return {
            "total_matches": 0,
            "matches": [],
            "limit_reached": False,
            "has_more": False,
            "truncated": False,
            "next_offset": None,
            "next_cursor": None,
            "pagination": build_pagination_metadata(
                offset=validated_offset,
                limit=validated_limit,
                returned=0,
                total=0,
                has_more=False,
                truncated=False,
            ),
        }

    pattern, norm_query = _compile_search_matcher(
        query,
        match_case=match_case,
        exact_match=exact_match,
        use_regex=use_regex,
    )

    with workbook_session(filename, mode="read") as wb:
        sheets_to_search: list[Any] = (
            [resolve_sheet(wb, sheet_name)] if sheet_name else wb.worksheets
        )
        matches: list[dict[str, Any]] = []
        cells_scanned = 0
        matched_seen = 0
        limit_reached = False
        scan_truncated = False
        value_truncated = False

        for ws in sheets_to_search:
            for row in ws.iter_rows():
                for cell in row:
                    cells_scanned += 1
                    if cells_scanned > MAX_SEARCH_CELLS:
                        scan_truncated = True
                        break
                    val = cell.value
                    if val is None:
                        continue
                    if not _cell_matches(
                        str(val),
                        pattern,
                        norm_query,
                        match_case=match_case,
                        exact_match=exact_match,
                        use_regex=use_regex,
                    ):
                        continue
                    matched_seen += 1
                    if matched_seen <= validated_offset:
                        continue
                    if len(matches) >= validated_limit:
                        limit_reached = True
                        break
                    is_formula = isinstance(val, str) and val.startswith("=")
                    clipped_val, was_clipped = truncate_text(val, validated_chars)
                    if was_clipped:
                        value_truncated = True
                    matches.append(
                        {
                            "sheet": ws.title,
                            "cell": cell.coordinate,
                            "value": clipped_val,
                            "is_formula": is_formula,
                            "data_type": cell.data_type,
                        }
                    )
                if scan_truncated or limit_reached:
                    break
            if scan_truncated or limit_reached:
                break

        has_more = limit_reached or scan_truncated
        truncated = has_more or value_truncated
        next_offset = (validated_offset + len(matches)) if has_more else None
        next_cursor = str(next_offset) if next_offset is not None else None
        result: dict[str, Any] = {
            "total_matches": len(matches),
            "matches": matches,
            "limit_reached": limit_reached,
            "has_more": has_more,
            "truncated": truncated,
            "next_offset": next_offset,
            "next_cursor": next_cursor,
            "pagination": build_pagination_metadata(
                offset=validated_offset,
                limit=validated_limit,
                returned=len(matches),
                total=None if has_more else matched_seen,
                has_more=has_more,
                truncated=truncated,
                next_offset=next_offset,
                next_cursor=next_cursor,
            ),
        }
        if scan_truncated:
            result["scan_truncated"] = True
        return result


def _record_cell_stat(
    stats: _ColumnStats, val: Any, max_sample_chars: int | None = None
) -> bool:
    if val is None or val == "":
        stats.null_count += 1
        return False

    stats.non_null += 1
    if isinstance(val, bool):
        stats.types.add("boolean")
    elif isinstance(val, int | float):
        stats.types.add("integer" if isinstance(val, int) else "float")
        if stats.numeric_min is None or val < stats.numeric_min:
            stats.numeric_min = val
        if stats.numeric_max is None or val > stats.numeric_max:
            stats.numeric_max = val
    elif isinstance(val, datetime | date):
        stats.types.add("datetime")
    else:
        stats.types.add("string")

    if len(stats.distinct_samples) < 6:
        sample_text, was_clipped = truncate_text(str(val), max_sample_chars)
        stats.distinct_samples.add(str(sample_text))
        return was_clipped
    return False


def _build_column_summaries(
    headers: list[str],
    col_stats: list[_ColumnStats],
    col_indices: list[int],
) -> list[dict[str, Any]]:
    summaries: list[dict[str, Any]] = []
    for pos, orig_idx in enumerate(col_indices):
        stats = col_stats[pos]
        letter = get_column_letter(orig_idx + 1)
        raw_header = headers[orig_idx] if headers[orig_idx] else f"Column {letter}"
        types_set = stats.types
        if not types_set:
            detected_type = "empty"
        elif len(types_set) == 1:
            detected_type = next(iter(types_set))
        elif types_set == {"integer", "float"}:
            detected_type = "numeric"
        else:
            detected_type = "mixed"

        col_info: dict[str, Any] = {
            "column": letter,
            "header": raw_header,
            "detected_type": detected_type,
            "non_null_count": stats.non_null,
            "null_count": stats.null_count,
            "samples": sorted(stats.distinct_samples)[:5],
        }
        if stats.numeric_min is not None:
            col_info["min"] = stats.numeric_min
            col_info["max"] = stats.numeric_max
        summaries.append(col_info)
    return summaries


def profile_worksheet(
    filename: str,
    sheet_name: str | None = None,
    sample_rows: int | None = None,
    col_offset: int = 0,
    col_limit: int | None = None,
    max_sample_chars: int | None = None,
) -> dict[str, Any]:
    """Generate lightweight column-level summary and statistical profiling for a worksheet.

    Token-efficient: inspects data types, null counts, min/max, and distinct samples
    with optional column pagination and sample truncation.
    """
    if sample_rows is not None and (isinstance(sample_rows, bool) or sample_rows < 1):
        raise ValidationError("sample_rows must be >= 1.")
    validated_col_offset = validate_offset(col_offset, name="col_offset")
    validated_col_limit = validate_limit(
        col_limit,
        default=DEFAULT_PROFILE_COL_LIMIT,
        maximum=MAX_PROFILE_COL_LIMIT,
        name="col_limit",
    )
    validated_sample_chars = validate_max_chars(
        max_sample_chars, default=DEFAULT_SAMPLE_CHARS, name="max_sample_chars"
    )

    with workbook_session(filename, mode="read", data_only=True) as wb:
        ws = resolve_sheet(wb, sheet_name)
        row_iter = ws.iter_rows(values_only=True)
        try:
            first_row = next(row_iter)
        except StopIteration:
            return {
                "sheet_name": ws.title,
                "total_rows": 0,
                "total_columns": 0,
                "columns": [],
                "sampled_rows": 0,
                "has_more": False,
                "truncated": False,
                "next_col_offset": None,
                "pagination": build_pagination_metadata(
                    offset=validated_col_offset,
                    limit=validated_col_limit,
                    returned=0,
                    total=0,
                    has_more=False,
                    truncated=False,
                ),
            }

        columns_truncated = len(first_row) > MAX_PROFILE_COLUMNS
        headers = [str(c or "").strip() for c in first_row[:MAX_PROFILE_COLUMNS]]
        num_cols = len(headers)
        selected_indices = list(
            range(
                validated_col_offset,
                min(num_cols, validated_col_offset + validated_col_limit),
            )
        )
        col_stats = [_ColumnStats() for _ in selected_indices]
        page_width = max(len(selected_indices), 1)

        effective_row_limit = (
            min(sample_rows, MAX_PROFILE_ROWS)
            if sample_rows is not None
            else MAX_PROFILE_ROWS
        )
        total_sampled = 0
        cells_scanned = 0
        scan_truncated = False
        sample_truncated = False
        for row in row_iter:
            if total_sampled >= effective_row_limit:
                if sample_rows is None or sample_rows > MAX_PROFILE_ROWS:
                    scan_truncated = True
                break
            if cells_scanned + page_width > MAX_PROFILE_CELLS:
                scan_truncated = True
                break
            total_sampled += 1
            cells_scanned += page_width
            for pos, c_idx in enumerate(selected_indices):
                if _record_cell_stat(
                    col_stats[pos],
                    row[c_idx] if c_idx < len(row) else None,
                    validated_sample_chars,
                ):
                    sample_truncated = True

        returned_cols = len(selected_indices)
        next_col_offset = (
            validated_col_offset + returned_cols
            if (validated_col_offset + returned_cols) < num_cols
            else None
        )
        has_more = next_col_offset is not None or columns_truncated
        truncated = has_more or scan_truncated or sample_truncated
        result: dict[str, Any] = {
            "sheet_name": ws.title,
            "total_columns": num_cols,
            "sampled_data_rows": total_sampled,
            "columns": _build_column_summaries(headers, col_stats, selected_indices),
            "has_more": has_more,
            "truncated": truncated,
            "next_col_offset": next_col_offset,
            "pagination": build_pagination_metadata(
                offset=validated_col_offset,
                limit=validated_col_limit,
                returned=returned_cols,
                total=num_cols,
                has_more=has_more,
                truncated=truncated,
                next_offset=next_col_offset,
            ),
        }
        if scan_truncated:
            result["scan_truncated"] = True
        if columns_truncated:
            result["columns_truncated"] = True
        return result


def _outline_single_sheet(ws: Any, name: str) -> tuple[SheetOutline, int]:
    max_r = ws.max_row or 0
    max_c = ws.max_column or 0
    dim = (
        getattr(ws, "dimensions", None)
        or f"A1:{get_column_letter(max(max_c, 1))}{max(max_r, 1)}"
    )

    headers: list[str] = []
    header_row_idx = 1
    formula_count = 0
    has_formulas = False
    sheet_populated = 0
    sheet_warnings: list[str] = []

    if max_r > 0 and max_c > 0:
        best_headers: list[str] = []
        best_row = 1
        for r_idx, row in enumerate(
            ws.iter_rows(
                min_row=1,
                max_row=min(max_r, 5),
                max_col=min(max_c, 50),
                values_only=True,
            ),
            start=1,
        ):
            row_vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
            if len(row_vals) > len(best_headers):
                best_headers = row_vals
                best_row = r_idx
            if len(best_headers) >= 2:
                break

        headers = best_headers
        header_row_idx = best_row

        for row_cells in ws.iter_rows(
            min_row=1,
            max_row=min(max_r, 500),
            max_col=min(max_c, 50),
            values_only=False,
        ):
            for cell in row_cells:
                val = cell.value
                if val is not None:
                    sheet_populated += 1
                    if isinstance(val, str) and val.startswith("="):
                        has_formulas = True
                        formula_count += 1

        if max_r > 500 or max_c > 50:
            sheet_warnings.append(
                f"Inspection capped at 500 rows and 50 cols (sheet dimensions: {max_r}x{max_c})"
            )

    return (
        SheetOutline(
            name=name,
            max_row=max_r,
            max_column=max_c,
            dimension=dim,
            headers=headers,
            header_row=header_row_idx,
            has_formulas=has_formulas,
            formula_count=formula_count,
            warnings=sheet_warnings,
        ),
        sheet_populated,
    )


def inspect_workbook_outline(
    filename: str,
    sheet_offset: int = 0,
    sheet_limit: int | None = None,
) -> WorkbookOutline:
    """Inspect structural outline of workbook without loading full cell grids into context."""
    validated_offset = validate_offset(sheet_offset, name="sheet_offset")
    validated_limit = validate_limit(
        sheet_limit,
        default=DEFAULT_SHEET_LIMIT,
        maximum=MAX_SHEET_LIMIT,
        name="sheet_limit",
    )
    sheet_outlines: list[SheetOutline] = []
    total_cells = 0

    with workbook_session(filename, mode="read", data_only=False) as wb:
        all_names = wb.sheetnames
        total_sheets = len(all_names)
        selected_names = all_names[
            validated_offset : validated_offset + validated_limit
        ]
        for name in selected_names:
            outline, sheet_populated = _outline_single_sheet(wb[name], name)
            total_cells += sheet_populated
            sheet_outlines.append(outline)

    has_more = (validated_offset + len(sheet_outlines)) < total_sheets
    next_sheet_offset = (validated_offset + len(sheet_outlines)) if has_more else None
    pagination = PaginationMetadata(
        offset=validated_offset,
        limit=validated_limit,
        returned=len(sheet_outlines),
        total=total_sheets,
        has_more=has_more,
        truncated=has_more,
        next_offset=next_sheet_offset,
        next_cursor=None,
    )
    return WorkbookOutline(
        filename=filename,
        sheet_count=total_sheets,
        total_sheets=total_sheets,
        sheets=sheet_outlines,
        total_cells_populated=total_cells,
        has_more=has_more,
        truncated=has_more,
        next_sheet_offset=next_sheet_offset,
        pagination=pagination,
    )
