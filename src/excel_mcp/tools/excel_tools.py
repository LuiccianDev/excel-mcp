"""Workbook and document management tools for Excel MCP Server."""

from __future__ import annotations


from excel_mcp.core.workbook import create_sheet, create_workbook
from excel_mcp.models.response_models import (
    DocumentListResult,
    ExcelFileEntry,
    ToolResponse,
    WorkbookCreatedResult,
    WorksheetCreatedResult,
)
from excel_mcp.utils.file_utils import list_excel_files_in_directory
from excel_mcp.utils.guards import tool_guard


@tool_guard(path_param="filename")
def create_excel_workbook(filename: str) -> ToolResponse[WorkbookCreatedResult]:
    """Create an empty Excel workbook (.xlsx) in a secure, validated path.

    Note: For new reports or formatted tables, prefer `excel_build_workbook` to create sheets, data, styles, and charts in one call.

    Args:
        filename (str): Name or path of the workbook to create (e.g., "data/reporte_diario").

    Returns:
        ToolResponse[WorkbookCreatedResult]: Typed response with workbook filepath and active sheet.
    """
    result = create_workbook(filename)
    return ToolResponse(
        status="success",
        data=WorkbookCreatedResult(
            filepath=result["filepath"],
            active_sheet=result["active_sheet"],
        ),
        message=result["message"],
    )


@tool_guard(path_param="filename")
def create_excel_worksheet(
    filename: str, sheet_name: str
) -> ToolResponse[WorksheetCreatedResult]:
    """Add a new worksheet to an existing Excel workbook.

    Args:
        filename (str): Path to the existing Excel workbook (e.g., "reports/monthly_report.xlsx").
        sheet_name (str): Name of the new worksheet to add. Must be unique and valid per Excel rules.

    Returns:
        ToolResponse[WorksheetCreatedResult]: Typed response indicating success or describing the error.
    """
    result = create_sheet(filename, sheet_name)
    resolved_sheet = (
        result.get("sheet_name") or result.get("active_sheet") or sheet_name
    )
    return ToolResponse(
        status="success",
        data=WorksheetCreatedResult(
            filepath=result["filepath"],
            sheet_name=resolved_sheet,
            active_sheet=result.get("active_sheet"),
        ),
        message=result["message"],
    )


@tool_guard()
def list_excel_documents() -> ToolResponse[DocumentListResult]:
    """List all .xlsx files in the allowed directories.

    Returns:
        ToolResponse[DocumentListResult]: Typed response with document count and file metadata entries.
    """
    files = list_excel_files_in_directory()
    entries = [ExcelFileEntry.model_validate(item) for item in files]
    return ToolResponse(
        status="success",
        data=DocumentListResult(count=len(entries), files=entries),
        message=f"Found {len(entries)} Excel document(s)",
    )
