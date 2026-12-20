"""Search and profiling operations for Excel MCP Server.

Provides cell discovery without full grid extraction and column-level profiling
for fast, token-efficient sheet inspection.
"""

from __future__ import annotations

from collections.abc import Iterator, Sequence
from dataclasses import dataclass, field
from datetime import date, datetime
from itertools import chain, islice
import logging
from pathlib import Path
import time
from typing import Any, Final

import regex

from excel_mcp.core._io import resolve_sheet
from excel_mcp.core._read_backend import open_read_workbook
from excel_mcp.core._search_outline import (
    _outline_single_sheet as _outline_single_sheet,
    _score_header_row as _score_header_row,
    inspect_workbook_outline as inspect_workbook_outline,
)
from excel_mcp.core._search_regex import (
    MAX_BOUNDED_QUANTIFIER_HARD_LIMIT as MAX_BOUNDED_QUANTIFIER_HARD_LIMIT,
    MAX_BOUNDED_QUANTIFIER_UPPER as MAX_BOUNDED_QUANTIFIER_UPPER,
    MAX_OPTIONAL_QUANTIFIERS_PER_BRANCH as MAX_OPTIONAL_QUANTIFIERS_PER_BRANCH,
    MAX_REGEX_LENGTH,
    MAX_SEARCH_CELLS,
    MAX_SEARCH_CELL_TEXT_LENGTH,
    MAX_SEARCH_WALL_TIME_SECONDS,
    PER_CELL_REGEX_TIMEOUT_SECONDS,
    _GroupFrame as _GroupFrame,
    _has_nested_quantifier,
    _is_escaped_backref as _is_escaped_backref,
    _parse_group_open as _parse_group_open,
    _read_brace_quantifier as _read_brace_quantifier,
)
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.utils.cell_utils import get_column_letter

logger = logging.getLogger(__name__)

MAX_FIND_RESULTS: Final[int] = 500
MAX_PROFILE_ROWS: Final[int] = 50_000
MAX_PROFILE_COLUMNS: Final[int] = 500
MAX_PROFILE_CELLS: Final[int] = 500_000
HEADER_SCAN_ROWS: Final[int] = 5
DEFAULT_MAX_SAMPLE_CHARS: Final[int] = 80


@dataclass
class _ColumnStats:
    non_null: int = 0
    null_count: int = 0
    types: set[str] = field(default_factory=set)
    numeric_min: int | float | None = None
    numeric_max: int | float | None = None
    distinct_samples: set[str] = field(default_factory=set)


def _validate_find_params(
    max_results: int,
    offset: int,
    max_value_chars: int | None,
) -> None:
    if (
        isinstance(max_results, bool)
        or not isinstance(max_results, int)
        or max_results < 1
        or max_results > MAX_FIND_RESULTS
    ):
        raise ValidationError(
            f"max_results must be an integer between 1 and {MAX_FIND_RESULTS}."
        )
    if isinstance(offset, bool) or not isinstance(offset, int) or offset < 0:
        raise ValidationError("offset must be an integer >= 0.")
    if max_value_chars is not None and (
        isinstance(max_value_chars, bool)
        or not isinstance(max_value_chars, int)
        or max_value_chars < 1
    ):
        raise ValidationError("max_value_chars must be an integer >= 1 or None.")


def _infer_data_type(val: Any) -> str:
    if isinstance(val, bool):
        return "b"
    if isinstance(val, int | float):
        return "n"
    if isinstance(val, datetime | date):
        return "d"
    if isinstance(val, str) and val.startswith("="):
        return "f"
    return "s"


def _format_match_entry_from_value(
    coord: str,
    val: Any,
    *,
    data_type: str | None = None,
    max_value_chars: int | None,
    include_metadata: bool,
) -> dict[str, Any]:
    is_formula = isinstance(val, str) and val.startswith("=")
    display_val = val
    was_truncated = False

    if (
        isinstance(val, str)
        and max_value_chars is not None
        and len(val) > max_value_chars
    ):
        if max_value_chars > 3:
            display_val = f"{val[: max_value_chars - 3]}..."
        else:
            display_val = val[:max_value_chars]
        was_truncated = True

    entry: dict[str, Any] = {
        "cell": coord,
        "value": display_val,
    }
    if include_metadata:
        entry["is_formula"] = is_formula
        entry["data_type"] = (
            data_type if data_type is not None else _infer_data_type(val)
        )
    elif is_formula:
        entry["is_formula"] = True

    if was_truncated:
        entry["truncated"] = True

    return entry


def _format_match_entry(
    cell: Any,
    val: Any,
    *,
    max_value_chars: int | None,
    include_metadata: bool,
) -> dict[str, Any]:
    return _format_match_entry_from_value(
        cell.coordinate,
        val,
        data_type=cell.data_type,
        max_value_chars=max_value_chars,
        include_metadata=include_metadata,
    )


def _iter_sheet_cells(
    ws: Any, *, use_values_only: bool
) -> Iterator[tuple[str, Any, str | None]]:
    """Yield (coordinate, value, data_type) tuples without creating Cell objects in values-only mode."""
    if use_values_only:
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            for c_idx, val in enumerate(row, start=1):
                yield (f"{get_column_letter(c_idx)}{r_idx}", val, None)
        return
    for row in ws.iter_rows():
        for cell in row:
            val = cell.value
            if val is None:
                yield ("", None, None)
            else:
                yield (cell.coordinate, val, cell.data_type)


def _matches_cell_query(
    val_str: str,
    *,
    use_regex: bool,
    pattern: Any,
    exact_match: bool,
    match_case: bool,
    norm_query: str,
) -> tuple[bool, bool]:
    """Return (matched, was_text_truncated) for a cell string against a search query."""
    if use_regex and pattern is not None:
        truncated = len(val_str) > MAX_SEARCH_CELL_TEXT_LENGTH
        candidate = val_str[:MAX_SEARCH_CELL_TEXT_LENGTH] if truncated else val_str
        try:
            return bool(
                pattern.search(candidate, timeout=PER_CELL_REGEX_TIMEOUT_SECONDS)
            ), truncated
        except TimeoutError as exc:
            raise ValidationError(
                "Regex search timed out; simplify the regex pattern."
            ) from exc
    if exact_match:
        return (
            (val_str == norm_query) if match_case else (val_str.lower() == norm_query),
            False,
        )
    return (
        (norm_query in val_str) if match_case else (norm_query in val_str.lower()),
        False,
    )


def find_cells_in_workbook(
    filename: str,
    query: str,
    sheet_name: str | None = None,
    match_case: bool = False,
    exact_match: bool = False,
    use_regex: bool = False,
    max_results: int = 100,
    offset: int = 0,
    max_value_chars: int | None = 80,
    include_metadata: bool = False,
    search_values: bool = False,
) -> dict[str, Any]:
    """Search for cells containing text or pattern across one or all worksheets.

    Returns matches grouped by sheet name with compact entries, optional value
    truncation, lookahead pagination, and optional cached formula value search.
    """
    _validate_find_params(max_results, offset, max_value_chars)

    if not query:
        path = Path(filename).resolve()
        if not path.exists():
            raise FileNotFoundError(f"Workbook not found: {path.name}")
        return {
            "matches_by_sheet": {},
            "returned_matches": 0,
            "offset": offset,
            "has_more": False,
        }

    pattern: Any = None
    norm_query = ""
    if use_regex:
        if len(query) > MAX_REGEX_LENGTH:
            raise ValidationError(
                f"Regex query exceeds maximum length of {MAX_REGEX_LENGTH} characters."
            )
        if _has_nested_quantifier(query):
            raise ValidationError(
                "Regex query contains nested quantifiers or unsafe constructs that may cause catastrophic backtracking."
            )
        flags = 0 if match_case else regex.IGNORECASE
        try:
            pattern = regex.compile(query, flags)
        except regex.error as exc:
            raise ValidationError(f"Invalid regex pattern: {exc}") from exc
    else:
        norm_query = query if match_case else query.lower()

    use_values_only = search_values
    with open_read_workbook(
        filename,
        include_formulas=not search_values,
        streaming_read=True,
    ) as wb:
        if sheet_name:
            sheets_to_search: list[Any] = [resolve_sheet(wb, sheet_name)]
        else:
            sheets_to_search = wb.worksheets

        matches_by_sheet: dict[str, list[dict[str, Any]]] = {}
        matched_seen = 0
        returned_matches = 0
        cells_scanned = 0
        scan_truncated = False
        deadline = time.monotonic() + MAX_SEARCH_WALL_TIME_SECONDS

        for ws in sheets_to_search:
            for coord, val, cell_dtype in _iter_sheet_cells(
                ws, use_values_only=use_values_only
            ):
                cells_scanned += 1
                if cells_scanned > MAX_SEARCH_CELLS or time.monotonic() > deadline:
                    return {
                        "matches_by_sheet": matches_by_sheet,
                        "returned_matches": returned_matches,
                        "offset": offset,
                        "has_more": False,
                        "scan_truncated": True,
                    }
                if val is None:
                    continue

                val_str = str(val)
                matched, cell_truncated = _matches_cell_query(
                    val_str,
                    use_regex=use_regex,
                    pattern=pattern,
                    exact_match=exact_match,
                    match_case=match_case,
                    norm_query=norm_query,
                )
                if cell_truncated:
                    scan_truncated = True

                if not matched:
                    continue

                matched_seen += 1
                if matched_seen <= offset:
                    continue

                if returned_matches >= max_results:
                    res: dict[str, Any] = {
                        "matches_by_sheet": matches_by_sheet,
                        "returned_matches": returned_matches,
                        "offset": offset,
                        "has_more": True,
                        "next_offset": offset + returned_matches,
                    }
                    if scan_truncated:
                        res["scan_truncated"] = True
                    return res

                entry = _format_match_entry_from_value(
                    coord,
                    val,
                    data_type=cell_dtype,
                    max_value_chars=max_value_chars,
                    include_metadata=include_metadata,
                )
                matches_by_sheet.setdefault(ws.title, []).append(entry)
                returned_matches += 1

        final_res: dict[str, Any] = {
            "matches_by_sheet": matches_by_sheet,
            "returned_matches": returned_matches,
            "offset": offset,
            "has_more": False,
        }
        if scan_truncated:
            final_res["scan_truncated"] = True
        return final_res


def _detect_header_row(
    candidate_rows: Sequence[tuple[Any, ...]],
) -> tuple[int, list[str]]:
    """Inspect up to HEADER_SCAN_ROWS initial rows and select the best header row.

    Chooses the first row with at least 2 non-empty cells, or otherwise the most
    populated row (defaulting to row 1 when all candidate rows are empty).
    """
    best_headers: list[str] = []
    best_row = 1
    for r_idx, row in enumerate(candidate_rows[:HEADER_SCAN_ROWS], start=1):
        row_vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
        if len(row_vals) > len(best_headers):
            best_headers = row_vals
            best_row = r_idx
        if len(best_headers) >= 2:
            break
    return best_row, best_headers


def _truncate_sample(text: str, max_sample_chars: int) -> str:
    if len(text) <= max_sample_chars:
        return text
    if max_sample_chars <= 3:
        return text[:max_sample_chars]
    return f"{text[: max_sample_chars - 3]}..."


def _empty_profile_result(sheet_name: str) -> dict[str, Any]:
    return {
        "sheet_name": sheet_name,
        "header_row": None,
        "total_columns": 0,
        "sampled_data_rows": 0,
        "columns": [],
    }


def _record_cell_stat(
    stats: _ColumnStats,
    val: Any,
    max_sample_chars: int = DEFAULT_MAX_SAMPLE_CHARS,
) -> None:
    if val is None or val == "":
        stats.null_count += 1
        return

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
        stats.distinct_samples.add(_truncate_sample(str(val), max_sample_chars))


def _build_column_summaries(
    headers: list[str],
    col_stats: list[_ColumnStats],
    include_empty_columns: bool = False,
) -> tuple[list[dict[str, Any]], list[str]]:
    summaries: list[dict[str, Any]] = []
    empty_columns: list[str] = []
    for c_idx, stats in enumerate(col_stats):
        letter = get_column_letter(c_idx + 1)
        types_set = stats.types
        if not types_set:
            detected_type = "empty"
        elif len(types_set) == 1:
            detected_type = next(iter(types_set))
        elif types_set == {"integer", "float"}:
            detected_type = "numeric"
        else:
            detected_type = "mixed"

        if detected_type == "empty" and not include_empty_columns:
            empty_columns.append(letter)
            continue

        raw_header = headers[c_idx] if headers[c_idx] else f"Column {letter}"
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
    return summaries, empty_columns


def profile_worksheet(
    filename: str,
    sheet_name: str | None = None,
    sample_rows: int | None = None,
    header_row: int | None = None,
    max_sample_chars: int = DEFAULT_MAX_SAMPLE_CHARS,
    include_empty_columns: bool = False,
) -> dict[str, Any]:
    """Generate lightweight column-level summary and statistical profiling for a worksheet.

    Token-efficient: automatically detects header rows (or honors an explicit
    1-based ``header_row``), inspects data types, null counts, min/max, and
    truncated distinct samples without transmitting full row payloads.
    """
    if sample_rows is not None and (
        isinstance(sample_rows, bool)
        or not isinstance(sample_rows, int)
        or sample_rows < 1
    ):
        raise ValidationError("sample_rows must be >= 1.")
    if header_row is not None and (
        isinstance(header_row, bool)
        or not isinstance(header_row, int)
        or header_row < 1
    ):
        raise ValidationError("header_row must be >= 1.")
    if (
        isinstance(max_sample_chars, bool)
        or not isinstance(max_sample_chars, int)
        or max_sample_chars < 1
    ):
        raise ValidationError("max_sample_chars must be >= 1.")

    with open_read_workbook(
        filename, include_formulas=False, streaming_read=True
    ) as wb:
        ws = resolve_sheet(wb, sheet_name)
        ws_max_col = ws.max_column
        iter_max_col = (
            min(ws_max_col, MAX_PROFILE_COLUMNS + 1)
            if ws_max_col is not None and ws_max_col > 0
            else MAX_PROFILE_COLUMNS + 1
        )
        row_iter = ws.iter_rows(max_col=iter_max_col, values_only=True)
        if header_row is None:
            buffered_rows = list(islice(row_iter, HEADER_SCAN_ROWS))
            if not buffered_rows:
                return _empty_profile_result(ws.title)
            resolved_header_row, _ = _detect_header_row(buffered_rows)
            header_cells = buffered_rows[resolved_header_row - 1]
            data_rows: Iterator[tuple[Any, ...]] = chain(
                buffered_rows[resolved_header_row:], row_iter
            )
        else:
            header_cells_opt = next(islice(row_iter, header_row - 1, header_row), None)
            if header_cells_opt is None:
                return _empty_profile_result(ws.title)
            resolved_header_row = header_row
            header_cells = header_cells_opt
            data_rows = row_iter

        if ws_max_col is None:
            effective_header_cells = list(header_cells)
            while effective_header_cells and effective_header_cells[-1] is None:
                effective_header_cells.pop()
            columns_truncated = len(effective_header_cells) > MAX_PROFILE_COLUMNS
            headers = [
                str(c).strip() if c is not None else ""
                for c in effective_header_cells[:MAX_PROFILE_COLUMNS]
            ]
        else:
            columns_truncated = len(header_cells) > MAX_PROFILE_COLUMNS
            headers = [
                str(c).strip() if c is not None else ""
                for c in header_cells[:MAX_PROFILE_COLUMNS]
            ]
        num_cols = len(headers)
        col_stats = [_ColumnStats() for _ in range(num_cols)]

        effective_row_limit = (
            min(sample_rows, MAX_PROFILE_ROWS)
            if sample_rows is not None
            else MAX_PROFILE_ROWS
        )
        total_sampled = 0
        cells_scanned = 0
        scan_truncated = False
        for row in data_rows:
            if total_sampled >= effective_row_limit:
                if sample_rows is None or sample_rows > MAX_PROFILE_ROWS:
                    scan_truncated = True
                break
            if cells_scanned + num_cols > MAX_PROFILE_CELLS:
                scan_truncated = True
                break
            total_sampled += 1
            cells_scanned += num_cols
            for c_idx in range(num_cols):
                _record_cell_stat(
                    col_stats[c_idx],
                    row[c_idx] if c_idx < len(row) else None,
                    max_sample_chars=max_sample_chars,
                )

        columns, empty_columns = _build_column_summaries(
            headers, col_stats, include_empty_columns=include_empty_columns
        )
        result: dict[str, Any] = {
            "sheet_name": ws.title,
            "header_row": resolved_header_row,
            "total_columns": num_cols,
            "sampled_data_rows": total_sampled,
            "columns": columns,
        }
        if empty_columns:
            result["empty_column_count"] = len(empty_columns)
            result["empty_columns"] = empty_columns
        if scan_truncated:
            result["scan_truncated"] = True
        if columns_truncated:
            result["columns_truncated"] = True
        return result
