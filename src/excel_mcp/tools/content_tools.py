"""Content reading and writing tools for Excel MCP Server."""

from __future__ import annotations

from typing import Any

from excel_mcp.core.data import read_excel_range_structured, write_data
from excel_mcp.utils.guards import tool_guard


@tool_guard(path_param="filename", read_only=True)
def read_data_from_excel(
    filename: str,
    sheet_name: str,
    start_cell: str = "A1",
    end_cell: str | None = None,
    preview_only: bool = False,
    include_formulas: bool = False,
    include_empty_rows: bool = False,
) -> dict[str, Any]:
    """Read a specific range of tabular data from an Excel worksheet in a compact, row-indexed format.

    Each returned row carries its real 1-based Excel row index (`{"row": int, "values": list[Any]}`)
    with trailing `None` values trimmed while preserving internal `None` values for exact column offsets
    relative to `start_col`.

    Note: Call `excel_get_workbook_outline` first on unfamiliar or large workbooks to inspect dimensions and headers without loading full cell matrices.

    Args:
        filename (str): Absolute or relative path to the Excel workbook (.xlsx). The extension is enforced automatically.
        sheet_name (str): Name of the worksheet to read from.
        start_cell (str, optional): Top-left cell reference (or `A1:D10` range) to read. Defaults to "A1".
        end_cell (str | None, optional): Bottom-right cell reference. If None, auto-detects populated bounds up to `MAX_USED_RANGE_SCAN_ROWS` x `MAX_USED_RANGE_SCAN_COLS` (raising `RangeError` if exceeded). Defaults to None.
        preview_only (bool, optional): If True, returns only a bounded preview subset for quick inspection. Defaults to False.
        include_formulas (bool, optional): If True, opens the workbook with `data_only=False` in a single pass to return `=` formula strings instead of cached values. Defaults to False.
        include_empty_rows (bool, optional): If True, includes blank rows (`values: []`) within the range for a continuous row grid. Defaults to False.

    Returns:
        dict[str, Any]: A dictionary containing `status` ("success" or "error"), `rows` (list of `{"row": int, "values": list[Any]}`), `range`, `start_col`, `row_count`, `empty`, and `message`.
    """
    result = read_excel_range_structured(
        filename=filename,
        sheet_name=sheet_name,
        start_cell=start_cell,
        end_cell=end_cell,
        preview_only=preview_only,
        include_formulas=include_formulas,
        include_empty_rows=include_empty_rows,
    )

    message = (
        f"No populated cells found in range {result['range']} of {sheet_name}"
        if result["empty"]
        else f"Successfully read {result['row_count']} rows from {sheet_name} ({result['range']})"
    )

    return {
        "status": "success",
        "rows": result["rows"],
        "range": result["range"],
        "start_col": result["start_col"],
        "row_count": result["row_count"],
        "empty": result["empty"],
        "message": message,
    }


@tool_guard(path_param="filename")
def write_data_to_excel(
    filename: str,
    sheet_name: str,
    data: list[list[Any]],
    start_cell: str = "A1",
) -> dict[str, Any]:
    """Write data to an Excel worksheet beginning at the specified cell, creating the workbook and worksheet automatically if they do not exist.

    Note: Prefer `excel_build_workbook` for new workbooks or `excel_batch_write_data` for multi-range updates in a single pass.

    Args:
        filename (str): Path to the workbook. The .xlsx extension is enforced.
        sheet_name (str): Target worksheet name. Created automatically if it does not exist.
        data (list[list[Any]]): 2-D list where each sub-list represents a row to write.
        start_cell (str, optional): Top-left cell where writing begins (e.g., "A1"). Defaults to "A1".

    Returns:
        dict[str, Any]: A status dictionary with status ("success" or "error"), message, active_sheet, and filepath.
    """
    return write_data(filename, sheet_name, data, start_cell)
