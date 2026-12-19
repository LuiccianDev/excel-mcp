"""Content reading and writing tools for Excel MCP Server."""

from __future__ import annotations

from typing import Any

from excel_mcp.core.data import read_excel_range, write_data
from excel_mcp.models.response_models import PaginatedReadResult
from excel_mcp.utils.guards import tool_guard


@tool_guard(path_param="filename", read_only=True)
def read_data_from_excel(
    filename: str,
    sheet_name: str,
    start_cell: str = "A1",
    end_cell: str | None = None,
    preview_only: bool = False,
    offset: int = 0,
    limit: int | None = None,
    max_cell_chars: int | None = None,
    max_bytes: int | None = None,
) -> dict[str, Any]:
    """Read a specific range of tabular data from an Excel worksheet with pagination and response budgets.

    Note: Call `excel_get_workbook_outline` first on unfamiliar or large workbooks to inspect dimensions and headers without loading full cell matrices.

    Args:
        filename (str): Absolute or relative path to the Excel workbook (.xlsx). The extension is enforced automatically.
        sheet_name (str): Name of the worksheet to read from.
        start_cell (str, optional): Top-left cell reference of the range to read. Defaults to "A1".
        end_cell (str | None, optional): Bottom-right cell reference. If None, reads populated columns within page bounds. Defaults to None.
        preview_only (bool, optional): If True, caps rows to the preview budget and reports truncation metadata. Defaults to False.
        offset (int, optional): Zero-based row offset from start_cell for pagination. Defaults to 0.
        limit (int | None, optional): Maximum rows to return in this page (default 100, max 1000). Defaults to None.
        max_cell_chars (int | None, optional): Maximum characters per string cell before truncating with '...'. Defaults to None (1000).
        max_bytes (int | None, optional): Maximum estimated UTF-8 JSON bytes for the data payload (default 65536). Defaults to None.

    Returns:
        dict[str, Any]: A dictionary containing status, data, rows_returned, total_rows, has_more, truncated, next_offset, next_start_cell, pagination, and message.
    """
    result: Any = read_excel_range(
        filename=filename,
        sheet_name=sheet_name,
        start_cell=start_cell,
        end_cell=end_cell,
        preview_only=preview_only,
        offset=offset,
        limit=limit,
        max_cell_chars=max_cell_chars,
        max_bytes=max_bytes,
        return_metadata=True,
    )

    if isinstance(result, PaginatedReadResult):
        data = result.data
        if not data and offset == 0:
            return {
                "status": "error",
                "message": "No data found in the specified range",
                "data": [],
            }
        return {
            "status": "success",
            "data": data,
            "rows_returned": result.rows_returned,
            "total_rows": result.total_rows,
            "has_more": result.has_more,
            "truncated": result.truncated,
            "next_offset": result.next_offset,
            "next_start_cell": result.next_start_cell,
            "bytes_estimated": result.bytes_estimated,
            "pagination": result.pagination.model_dump(),
            "message": f"Successfully read {len(data)} rows from {sheet_name}",
        }

    # Compatibility fallback for unit tests that mock read_excel_range with a plain list.
    if not result:
        return {
            "status": "error",
            "message": "No data found in the specified range",
            "data": [],
        }

    return {
        "status": "success",
        "data": result,
        "rows_returned": len(result),
        "total_rows": len(result),
        "has_more": False,
        "truncated": False,
        "next_offset": None,
        "next_start_cell": None,
        "message": f"Successfully read {len(result)} rows from {sheet_name}",
    }


@tool_guard(path_param="filename")
def write_data_to_excel(
    filename: str,
    sheet_name: str,
    data: list[list[Any]],
    start_cell: str = "A1",
) -> dict[str, Any]:
    """Write data to an existing Excel worksheet beginning at the specified cell.

    Note: Prefer `excel_build_workbook` for new workbooks or `excel_batch_write_data` for multi-range updates in a single pass.

    Args:
        filename (str): Path to the workbook. The .xlsx extension is enforced.
        sheet_name (str): Target worksheet name. Must already exist.
        data (list[list[Any]]): 2-D list where each sub-list represents a row to write.
        start_cell (str, optional): Top-left cell where writing begins (e.g., "A1"). Defaults to "A1".

    Returns:
        dict[str, Any]: A status dictionary with status ("success" or "error"), message, active_sheet, and filepath.
    """
    return write_data(filename, sheet_name, data, start_cell)
