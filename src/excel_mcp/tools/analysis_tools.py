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
    filename: str | None = None,
    file_path: str | None = None,
    query: str | None = None,
    sheet_name: str | None = None,
    match_case: bool = False,
    exact_match: bool = False,
    use_regex: bool = False,
    max_results: int = 100,
    offset: int = 0,
    max_cell_chars: int | None = None,
) -> dict[str, Any]:
    """Search for cells containing text or regular expression patterns across sheets.

    Token-efficient: returns only matching cell coordinates, sheet names, values,
    and pagination metadata without dumping the surrounding grid into LLM context.

    Args:
        filename: Path to the target .xlsx file.
        file_path: Alternative alias for filename.
        query: String or regex pattern to search for.
        sheet_name: Specific sheet name to search, or None to search all sheets.
        match_case: If True, search is case-sensitive.
        exact_match: If True, cell value must match query exactly.
        use_regex: If True, interprets query as a regular expression.
        max_results: Maximum number of matches to return (default 100, max 500).
        offset: Zero-based match offset for pagination (default 0).
        max_cell_chars: Maximum characters per matched string value before truncating with '...'.

    Returns:
        Structured list of matching cells with coordinates, values, formula flags, and pagination metadata.
    """
    if query is None:
        return {"status": "error", "message": "Missing required parameter 'query'."}
    assert filename is not None

    res = find_cells_in_workbook(
        filename=filename,
        query=query,
        sheet_name=sheet_name,
        match_case=match_case,
        exact_match=exact_match,
        use_regex=use_regex,
        max_results=max_results,
        offset=offset,
        max_cell_chars=max_cell_chars,
    )
    return {"status": "success", "data": res}


@tool_guard(path_param="filename", read_only=True)
def profile_sheet(
    filename: str | None = None,
    file_path: str | None = None,
    sheet_name: str | None = None,
    sample_rows: int | None = None,
    col_offset: int = 0,
    col_limit: int | None = None,
    max_sample_chars: int | None = None,
) -> dict[str, Any]:
    """Generate lightweight column-level profiling and statistical summaries for a worksheet.

    Token-efficient: reports detected column data types (numeric, integer, float,
    string, datetime, boolean), null counts, min/max for numerics, and distinct samples
    with optional column pagination and sample truncation.

    Args:
        filename: Path to the target .xlsx file.
        file_path: Alternative alias for filename.
        sheet_name: Specific sheet name to profile (defaults to active sheet).
        sample_rows: Maximum data rows to sample (default all rows up to safety cap).
        col_offset: Zero-based column offset for pagination (default 0).
        col_limit: Maximum columns to profile per page (default 50, max 200).
        max_sample_chars: Maximum characters per distinct sample value before truncating with '...'.

    Returns:
        Structured summary with column data types, min/max, nulls, samples, and pagination metadata.
    """
    assert filename is not None
    res = profile_worksheet(
        filename=filename,
        sheet_name=sheet_name,
        sample_rows=sample_rows,
        col_offset=col_offset,
        col_limit=col_limit,
        max_sample_chars=max_sample_chars,
    )
    return {"status": "success", "data": res}
