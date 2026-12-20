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

from excel_mcp.core._io import resolve_sheet, workbook_session
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.models.response_models import SheetOutline, WorkbookOutline
from excel_mcp.utils.cell_utils import get_column_letter
from excel_mcp.utils.limits import MAX_OUTLINE_SHEETS

logger = logging.getLogger(__name__)

MAX_REGEX_LENGTH: Final[int] = 256
MAX_SEARCH_CELLS: Final[int] = 500_000
MAX_SEARCH_CELL_TEXT_LENGTH: Final[int] = 10_000
MAX_SEARCH_WALL_TIME_SECONDS: Final[float] = 5.0
PER_CELL_REGEX_TIMEOUT_SECONDS: Final[float] = 0.05
MAX_BOUNDED_QUANTIFIER_UPPER: Final[int] = 20
MAX_BOUNDED_QUANTIFIER_HARD_LIMIT: Final[int] = 100
MAX_OPTIONAL_QUANTIFIERS_PER_BRANCH: Final[int] = 10
MAX_FIND_RESULTS: Final[int] = 500
MAX_PROFILE_ROWS: Final[int] = 50_000
MAX_PROFILE_COLUMNS: Final[int] = 500
MAX_PROFILE_CELLS: Final[int] = 500_000
HEADER_SCAN_ROWS: Final[int] = 5
DEFAULT_MAX_SAMPLE_CHARS: Final[int] = 80


@dataclass
class _GroupFrame:
    has_quantifier: bool = False
    has_alt: bool = False
    prev_unbounded_quant: bool = False
    branch_unbounded_count: int = 0
    has_wildcard_unbounded: bool = False
    branch_optional_count: int = 0

    def reset_branch(self) -> None:
        self.has_alt = True
        self.prev_unbounded_quant = False
        self.branch_unbounded_count = 0
        self.has_wildcard_unbounded = False
        self.branch_optional_count = 0


@dataclass
class _ColumnStats:
    non_null: int = 0
    null_count: int = 0
    types: set[str] = field(default_factory=set)
    numeric_min: int | float | None = None
    numeric_max: int | float | None = None
    distinct_samples: set[str] = field(default_factory=set)


def _read_brace_quantifier(
    pattern: str, start: int
) -> tuple[int, int, int | None] | None:
    if start >= len(pattern) or pattern[start] != "{":
        return None
    end = pattern.find("}", start + 1)
    if end == -1:
        return None
    body = pattern[start + 1 : end]
    match = regex.fullmatch(r"(\d+)(?:,(\d*))?|,(\d+)", body)
    if not match:
        return None
    if match.group(3) is not None:
        return end, 0, int(match.group(3))
    min_count = int(match.group(1))
    if "," not in body:
        return end, min_count, min_count
    max_str = match.group(2)
    return end, min_count, (int(max_str) if max_str else None)


def _is_escaped_backref(pattern: str, idx: int) -> bool:
    if idx + 1 >= len(pattern):
        return False
    nxt = pattern[idx + 1]
    return nxt in "123456789" or (
        nxt in ("g", "k") and idx + 2 < len(pattern) and pattern[idx + 2] == "<"
    )


def _parse_group_open(pattern: str, idx: int) -> tuple[int, bool, bool]:
    """Parse '(' group header. Returns (next_idx, is_backref, pushes_frame)."""
    if idx + 1 >= len(pattern) or pattern[idx + 1] != "?":
        return idx + 1, False, True
    rest = pattern[idx + 2 :]
    if rest.startswith("P="):
        return idx + 2, True, False
    if rest.startswith("#"):
        end = pattern.find(")", idx + 3)
        return (end + 1 if end != -1 else len(pattern)), False, False
    if rest.startswith("P<"):
        gt = pattern.find(">", idx + 4)
        return (gt + 1 if gt != -1 else idx + 2), False, True
    if rest.startswith(("<=", "<!")):
        return idx + 4, False, True
    if rest.startswith((":", "=", "!", ">")):
        return idx + 3, False, True
    flag_match = regex.match(r"[a-zA-Z-]+([:)])", rest)
    if flag_match:
        return idx + 2 + flag_match.end(), False, flag_match.group(1) == ":"
    return idx + 2, False, True


def _has_nested_quantifier(pattern: str) -> bool:
    stack: list[_GroupFrame] = [_GroupFrame()]
    in_char_class = escaped = last_closed_risky = False
    pending_atom = just_quantified = last_atom_is_wildcard = False
    idx = 0
    length = len(pattern)

    while idx < length:
        ch = pattern[idx]
        frame = stack[-1]
        if escaped:
            if not in_char_class:
                if pending_atom:
                    frame.prev_unbounded_quant = False
                pending_atom = True
                last_closed_risky = just_quantified = last_atom_is_wildcard = False
            escaped = False
            idx += 1
            continue
        if ch == "\\":
            if not in_char_class and _is_escaped_backref(pattern, idx):
                return True
            escaped = True
            if not in_char_class:
                last_closed_risky = False
            idx += 1
            continue
        if in_char_class:
            if ch == "]":
                in_char_class = just_quantified = last_atom_is_wildcard = False
                pending_atom = True
            idx += 1
            continue
        if ch == "[":
            if pending_atom:
                frame.prev_unbounded_quant = False
            in_char_class = True
            pending_atom = last_closed_risky = just_quantified = False
            last_atom_is_wildcard = False
            idx += 1
            continue
        if ch == "(":
            next_idx, is_backref, pushes_frame = _parse_group_open(pattern, idx)
            if is_backref:
                return True
            if pushes_frame:
                if pending_atom:
                    frame.prev_unbounded_quant = False
                stack.append(_GroupFrame())
                pending_atom = last_closed_risky = just_quantified = False
                last_atom_is_wildcard = False
            idx = next_idx
            continue
        if ch == ")":
            closed = stack.pop() if len(stack) > 1 else _GroupFrame()
            last_closed_risky = closed.has_quantifier or closed.has_alt
            pending_atom = True
            just_quantified = last_atom_is_wildcard = False
            if len(stack) > 1:
                stack[-1].has_quantifier |= closed.has_quantifier
                stack[-1].has_alt |= closed.has_alt
            idx += 1
            continue
        if ch == "|":
            frame.reset_branch()
            last_closed_risky = pending_atom = just_quantified = False
            last_atom_is_wildcard = False
            idx += 1
            continue
        if ch in "?+" and just_quantified:
            just_quantified = False
            idx += 1
            continue

        quant_end: int | None = None
        is_unbounded = False
        if ch in "+*":
            quant_end, is_unbounded = idx, True
        elif ch == "{":
            brace = _read_brace_quantifier(pattern, idx)
            if brace is not None:
                quant_end, _min_count, max_count = brace
                if (
                    max_count is not None
                    and max_count > MAX_BOUNDED_QUANTIFIER_HARD_LIMIT
                ):
                    return True
                is_unbounded = (
                    max_count is None or max_count > MAX_BOUNDED_QUANTIFIER_UPPER
                )

        if quant_end is not None:
            if last_closed_risky:
                return True
            if is_unbounded:
                if (
                    frame.prev_unbounded_quant
                    or frame.branch_unbounded_count >= 2
                    or frame.has_wildcard_unbounded
                    or (last_atom_is_wildcard and frame.branch_unbounded_count >= 1)
                ):
                    return True
                frame.branch_unbounded_count += 1
                frame.has_wildcard_unbounded |= last_atom_is_wildcard
            for group in stack[1:]:
                group.has_quantifier = True
            frame.prev_unbounded_quant = is_unbounded
            last_closed_risky = pending_atom = last_atom_is_wildcard = False
            just_quantified = True
            idx = quant_end + 1
            continue

        if ch == "?":
            frame.branch_optional_count += 1
            if frame.branch_optional_count > MAX_OPTIONAL_QUANTIFIERS_PER_BRANCH:
                return True
            for group in stack[1:]:
                group.has_quantifier = True
            pending_atom = last_atom_is_wildcard = False
            just_quantified = True
            idx += 1
            continue

        if pending_atom:
            frame.prev_unbounded_quant = False
        pending_atom = True
        last_closed_risky = just_quantified = False
        last_atom_is_wildcard = ch == "."
        idx += 1

    return False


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


def _format_match_entry(
    cell: Any,
    val: Any,
    *,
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
        "cell": cell.coordinate,
        "value": display_val,
    }
    if include_metadata:
        entry["is_formula"] = is_formula
        entry["data_type"] = cell.data_type
    elif is_formula:
        entry["is_formula"] = True

    if was_truncated:
        entry["truncated"] = True

    return entry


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

    with workbook_session(filename, mode="read", data_only=search_values) as wb:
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
            for row in ws.iter_rows():
                for cell in row:
                    cells_scanned += 1
                    if cells_scanned > MAX_SEARCH_CELLS or time.monotonic() > deadline:
                        return {
                            "matches_by_sheet": matches_by_sheet,
                            "returned_matches": returned_matches,
                            "offset": offset,
                            "has_more": False,
                            "scan_truncated": True,
                        }
                    val = cell.value
                    if val is None:
                        continue

                    val_str = str(val)
                    matched = False
                    if use_regex and pattern is not None:
                        candidate = val_str
                        if len(candidate) > MAX_SEARCH_CELL_TEXT_LENGTH:
                            candidate = candidate[:MAX_SEARCH_CELL_TEXT_LENGTH]
                            scan_truncated = True
                        try:
                            matched = bool(
                                pattern.search(
                                    candidate, timeout=PER_CELL_REGEX_TIMEOUT_SECONDS
                                )
                            )
                        except TimeoutError as exc:
                            raise ValidationError(
                                "Regex search timed out; simplify the regex pattern."
                            ) from exc
                    elif exact_match:
                        matched = (
                            (val_str == norm_query)
                            if match_case
                            else (val_str.lower() == norm_query)
                        )
                    else:
                        matched = (
                            (norm_query in val_str)
                            if match_case
                            else (norm_query in val_str.lower())
                        )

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

                    entry = _format_match_entry(
                        cell,
                        val,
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

    with workbook_session(filename, mode="read", data_only=True) as wb:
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


def _score_header_row(row: tuple[Any, ...]) -> tuple[list[tuple[int, str]], float]:
    """Score a candidate header row by non-empty count and non-formula text ratio."""
    entries: list[tuple[int, str]] = []
    text_count = 0
    numeric_count = 0

    for col_idx, val in enumerate(row, start=1):
        if val is None:
            continue
        text = str(val).strip()
        if not text:
            continue
        entries.append((col_idx, text))
        if isinstance(val, str):
            if not text.startswith("="):
                text_count += 1
        elif isinstance(val, int | float) and not isinstance(val, bool):
            numeric_count += 1

    non_empty = len(entries)
    if non_empty == 0:
        return [], 0.0

    text_ratio = text_count / non_empty
    numeric_ratio = numeric_count / non_empty
    score = non_empty * (1.0 + text_ratio - 0.5 * numeric_ratio)
    return entries, score


def _outline_single_sheet(ws: Any, name: str) -> tuple[SheetOutline, int]:
    max_r = ws.max_row or 0
    max_c = ws.max_column or 0
    dim = (
        getattr(ws, "dimensions", None)
        or f"A1:{get_column_letter(max(max_c, 1))}{max(max_r, 1)}"
    )

    headers: list[str] = []
    header_columns: dict[str, str] = {}
    header_row_idx = 1
    formula_count = 0
    has_formulas = False
    sheet_populated = 0
    sheet_warnings: list[str] = []

    if max_r > 0 and max_c > 0:
        header_scan_limit = min(max_r, 10)
        best_entries: list[tuple[int, str]] = []
        best_score = -1.0
        best_row = 1
        for r_idx, row in enumerate(
            ws.iter_rows(
                min_row=1,
                max_row=min(max_r, 500),
                max_col=min(max_c, 50),
                values_only=True,
            ),
            start=1,
        ):
            if r_idx <= header_scan_limit:
                row_entries, row_score = _score_header_row(row)
                if row_entries and row_score > best_score:
                    best_score = row_score
                    best_entries = row_entries
                    best_row = r_idx

            for val in row:
                if val is not None:
                    sheet_populated += 1
                    if isinstance(val, str) and val.startswith("="):
                        has_formulas = True
                        formula_count += 1

        headers = [text for _, text in best_entries]
        header_row_idx = best_row
        if best_entries:
            col_indices = [col_idx for col_idx, _ in best_entries]
            if col_indices != list(range(1, len(best_entries) + 1)):
                header_columns = {
                    get_column_letter(col_idx): text for col_idx, text in best_entries
                }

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
            header_columns=header_columns,
            has_formulas=has_formulas,
            formula_count=formula_count,
            warnings=sheet_warnings,
        ),
        sheet_populated,
    )


def inspect_workbook_outline(
    filename: str,
    sheet_name: str | None = None,
    offset: int = 0,
    limit: int | None = None,
) -> WorkbookOutline:
    """Inspect structural outline of workbook without loading full cell grids into context."""
    if offset < 0:
        raise ValidationError("offset must be greater than or equal to 0.")
    if limit is not None and limit < 1:
        raise ValidationError("limit must be greater than or equal to 1.")
    if sheet_name == "":
        raise ValidationError("Sheet name cannot be empty.")

    sheet_outlines: list[SheetOutline] = []
    total_cells = 0
    workbook_warnings: list[str] = []
    total_sheets = 0
    truncated = False

    with workbook_session(filename, mode="read", data_only=False) as wb:
        total_sheets = len(wb.sheetnames)
        if sheet_name is not None:
            ws = resolve_sheet(wb, sheet_name)
            outline, sheet_populated = _outline_single_sheet(ws, ws.title)
            total_cells += sheet_populated
            sheet_outlines.append(outline)
        else:
            available = wb.sheetnames[offset:]
            if limit is not None:
                selected_names = available[: min(limit, MAX_OUTLINE_SHEETS)]
                truncated = (offset + len(selected_names)) < total_sheets
            else:
                selected_names = available[:MAX_OUTLINE_SHEETS]
                if len(available) > MAX_OUTLINE_SHEETS:
                    truncated = True
                    workbook_warnings.append(
                        f"Workbook outline capped at {MAX_OUTLINE_SHEETS} of {total_sheets} sheets."
                    )
            for name in selected_names:
                outline, sheet_populated = _outline_single_sheet(wb[name], name)
                total_cells += sheet_populated
                sheet_outlines.append(outline)

    return WorkbookOutline(
        filename=filename,
        sheet_count=total_sheets,
        sheets=sheet_outlines,
        total_cells_populated=total_cells,
        warnings=workbook_warnings,
        truncated=truncated,
    )
