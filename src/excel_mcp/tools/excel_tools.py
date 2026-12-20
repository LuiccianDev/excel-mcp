"""Workbook and document management tools for Excel MCP Server."""

from __future__ import annotations

from typing import Any

from excel_mcp.core.workbook import create_sheet, create_workbook
from excel_mcp.models.response_models import PaginatedListResult
from excel_mcp.utils.file_utils import list_excel_files_in_directory
from excel_mcp.utils.guards import tool_guard
from excel_mcp.utils.pagination import (
    DEFAULT_LIST_LIMIT,
    MAX_LIST_LIMIT,
    build_pagination_metadata,
    validate_limit,
    validate_offset,
)


@tool_guard(path_param="filename")
def create_excel_workbook(filename: str) -> dict[str, Any]:
    """Create an empty Excel workbook (.xlsx) in a secure, validated path.

    Note: For new reports or formatted tables, prefer `excel_build_workbook` to create sheets, data, styles, and charts in one call.

    Args:
        filename (str): Name or path of the workbook to create (e.g., "data/reporte_diario").

    Returns:
        dict[str, Any]: A dictionary with status ("success" or "error"), message, active_sheet, and filepath.
    """
    result: dict[str, Any] = create_workbook(filename)
    return result


@tool_guard(path_param="filename")
def create_excel_worksheet(filename: str, sheet_name: str) -> dict[str, Any]:
    """Add a new worksheet to an existing Excel workbook.

    Args:
        filename (str): Path to the existing Excel workbook (e.g., "reports/monthly_report.xlsx").
        sheet_name (str): Name of the new worksheet to add. Must be unique and valid per Excel rules.

    Returns:
        dict[str, Any]: Dictionary indicating success or describing the error.
    """
    result: dict[str, Any] = create_sheet(filename, sheet_name)
    return result


@tool_guard()
def list_excel_documents(
    pattern: str | None = None,
    offset: int = 0,
    limit: int | None = None,
) -> dict[str, Any]:
    """List .xlsx files in the allowed directories with optional pattern filtering and pagination.

    Args:
        pattern (str | None, optional): Optional glob (e.g. 'sales_*.xlsx') or case-insensitive substring filter. Defaults to None.
        offset (int, optional): Zero-based file offset for pagination. Defaults to 0.
        limit (int | None, optional): Maximum files to return per page (default 100, max 500). Defaults to None.

    Returns:
        dict[str, Any]: A dictionary with status, count, total_count, files, has_more, truncated, next_offset, and pagination.
    """
    validated_offset = validate_offset(offset)
    validated_limit = validate_limit(
        limit, default=DEFAULT_LIST_LIMIT, maximum=MAX_LIST_LIMIT
    )
    res: Any = list_excel_files_in_directory(
        pattern=pattern,
        offset=validated_offset,
        limit=validated_limit,
        return_metadata=True,
    )
    if isinstance(res, PaginatedListResult):
        return {
            "status": "success",
            "count": res.count,
            "total_count": res.total_count,
            "files": res.files,
            "has_more": res.has_more,
            "truncated": res.truncated,
            "next_offset": res.next_offset,
            "pagination": res.pagination.model_dump(),
        }

    # Compatibility fallback for unit tests that mock list_excel_files_in_directory with a plain list.
    total_count = len(res)
    page = res[validated_offset : validated_offset + validated_limit]
    has_more = (validated_offset + len(page)) < total_count
    next_offset = (validated_offset + len(page)) if has_more else None
    return {
        "status": "success",
        "count": len(page),
        "total_count": total_count,
        "files": page,
        "has_more": has_more,
        "truncated": has_more,
        "next_offset": next_offset,
        "pagination": build_pagination_metadata(
            offset=validated_offset,
            limit=validated_limit,
            returned=len(page),
            total=total_count,
            has_more=has_more,
            truncated=has_more,
            next_offset=next_offset,
        ),
    }
