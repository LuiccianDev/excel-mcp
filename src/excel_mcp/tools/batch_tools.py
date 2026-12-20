"""Batch and composite document building tools for Excel MCP Server.

Provides high-efficiency tools to build full workbooks, worksheets, or insert
multiple tabular rows in a single pass, saving >90% tokens.
"""

from __future__ import annotations

from typing import Any

from excel_mcp.core.builder import SheetSpec, build_single_pass_workbook
from excel_mcp.core.data import batch_write_matrix
from excel_mcp.core.presets import PresetName
from excel_mcp.core.search import inspect_workbook_outline
from excel_mcp.utils.guards import tool_guard


@tool_guard(path_param="filename")
def build_workbook(
    filename: str,
    sheets: list[SheetSpec],
    preset: PresetName = "corporate",
    auto_fit: bool = True,
    font_name: str | None = None,
    font_size: float | None = None,
) -> dict[str, Any]:
    """Build a complete Excel workbook with typography, zebra striping, currency/date formats, formulas, and charts in a single pass.

    Args:
        filename: Path to the .xlsx file to create or overwrite.
        sheets: List of SheetSpec definitions specifying each worksheet's name, headers, rows, totals, charts, and data validations.
        preset: Visual styling preset ('corporate', 'financial', 'modern', 'compact').
        auto_fit: If True, calculates optimal column widths automatically.
        font_name: Optional uniform font family override across the entire workbook (e.g. 'Calibri', 'Arial').
        font_size: Optional uniform font size override in points (e.g. 11).

    Returns:
        Structured result summary including sheets created and total rows.
    """
    effective_sheets: list[SheetSpec] = (
        sheets
        if sheets
        else [
            SheetSpec(
                name="Sheet1",
                headers=["Column 1"],
                rows=[["No data provided"]],
            )
        ]
    )

    result = build_single_pass_workbook(
        filename=filename,
        sheets=effective_sheets,
        preset=preset,
        auto_fit=auto_fit,
        font_name=font_name,
        font_size=font_size,
    )
    return {"status": "success", "data": result.model_dump()}


@tool_guard(path_param="filename", read_only=True)
def get_workbook_outline(
    filename: str,
    sheet_name: str | None = None,
    offset: int = 0,
    limit: int | None = None,
) -> dict[str, Any]:
    """Inspect structural outline of an Excel workbook without dumping massive cell grids into LLM context.

    Args:
        filename: Path to the target .xlsx file.
        sheet_name: Optional worksheet name to inspect exclusively.
        offset: Zero-based sheet index offset for pagination (default: 0).
        limit: Optional maximum number of sheets to inspect starting from offset.

    Returns:
        Compact outline containing sheet names, dimensions (e.g. A1:H45),
        detected header titles, sparse column mappings, and formula presence.
    """
    outline = inspect_workbook_outline(
        filename,
        sheet_name=sheet_name,
        offset=offset,
        limit=limit,
    )
    return {"status": "success", "data": outline.model_dump(exclude_defaults=True)}


@tool_guard(path_param="filename")
def batch_write_data(
    filename: str,
    data_matrix: list[list[Any]],
    sheet_name: str | None = None,
    start_cell: str = "A1",
) -> dict[str, Any]:
    """Write a 2D matrix of values or formulas into a worksheet starting from a specific cell in one atomic operation.

    Args:
        filename: Path to the target .xlsx file.
        data_matrix: 2D array of values or formula strings to write.
        sheet_name: Worksheet name (defaults to active sheet if omitted).
        start_cell: Top-left coordinate (e.g., 'A1', 'B5').

    Returns:
        Summary of updated cell range and row/column counts.
    """
    if not data_matrix:
        return {"status": "error", "message": "data_matrix cannot be empty."}

    result = batch_write_matrix(
        filename=filename,
        sheet_name=sheet_name,
        start_cell=start_cell,
        data_matrix=data_matrix,
    )
    return {"status": "success", "data": result.model_dump()}
