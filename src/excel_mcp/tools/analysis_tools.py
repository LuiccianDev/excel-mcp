"""Analysis and search tools for Excel MCP Server.

Provides tools for discovering cells matching text/regex queries and profiling
worksheet column data types, nulls, and statistics without context window bloat.
"""

from __future__ import annotations

from typing import Any

from excel_mcp.core.search import find_cells_in_workbook, profile_worksheet
from excel_mcp.utils.guards import tool_guard


@tool_guard(path_param="filename", read_only=True)
def find_cells(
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
    """Search for cells containing text or regular expression patterns across sheets.

    Token-efficient: groups compact matches by sheet name (`matches_by_sheet`)
    with value truncation, lookahead pagination, and optional cached formula
    value search without dumping the surrounding grid into LLM context.

    Args:
        filename: Path to the target .xlsx file.
        query: String or regex pattern to search for.
        sheet_name: Specific sheet name to search, or None to search all sheets.
        match_case: If True, search is case-sensitive.
        exact_match: If True, cell value must match query exactly.
        use_regex: If True, interprets query as a regular expression.
        max_results: Maximum number of matches to return per page (1-500, default 100).
        offset: Number of matching cells to skip for pagination (default 0).
        max_value_chars: Truncate long string values with `...` at this length (default 80; None disables truncation).
        include_metadata: If True, include `data_type` and `is_formula` on every match entry.
        search_values: If True, open workbook with `data_only=True` to search cached formula results.

    Returns:
        Sheet-grouped matches (`matches_by_sheet`) with pagination metadata
        (`returned_matches`, `offset`, `has_more`, and optional `next_offset`).
    """
    res = find_cells_in_workbook(
        filename=filename,
        query=query,
        sheet_name=sheet_name,
        match_case=match_case,
        exact_match=exact_match,
        use_regex=use_regex,
        max_results=max_results,
        offset=offset,
        max_value_chars=max_value_chars,
        include_metadata=include_metadata,
        search_values=search_values,
    )
    return {"status": "success", "data": res}


@tool_guard(path_param="filename", read_only=True)
def profile_sheet(
    filename: str,
    sheet_name: str | None = None,
    sample_rows: int | None = None,
    header_row: int | None = None,
    max_sample_chars: int = 80,
    include_empty_columns: bool = False,
) -> dict[str, Any]:
    """Generate lightweight column-level profiling and statistical summaries for a worksheet.

    Token-efficient: automatically detects header rows (or uses an explicit
    1-based ``header_row``), reports detected column data types (numeric, integer,
    float, string, datetime, boolean), null counts, min/max for numerics,
    truncated distinct samples, and compact empty-column summaries without
    transmitting full row payloads.

    Args:
        filename: Path to the target .xlsx file.
        sheet_name: Specific sheet name to profile (defaults to active sheet).
        sample_rows: Maximum data rows to sample (default all rows).
        header_row: Optional 1-based header row index (defaults to automatic
            detection over the first 5 rows).
        max_sample_chars: Maximum character length per distinct sample value
            before truncation with ``...`` (default 80).
        include_empty_columns: If True, include columns with ``detected_type == "empty"``
            in ``columns``; if False (default), omit them and summarize via
            ``empty_column_count`` and ``empty_columns``.

    Returns:
        Structured summary with detected header row, column data types, min/max,
        nulls, and sample values.
    """
    res = profile_worksheet(
        filename=filename,
        sheet_name=sheet_name,
        sample_rows=sample_rows,
        header_row=header_row,
        max_sample_chars=max_sample_chars,
        include_empty_columns=include_empty_columns,
    )
    return {"status": "success", "data": res}
