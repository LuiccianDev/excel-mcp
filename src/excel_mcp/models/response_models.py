"""Pydantic response models for Excel MCP Server.

These models provide structured, typed outputs for MCP tools,
optimizing context consumption and enabling programmatic LLM processing.
"""

from __future__ import annotations

from typing import Any

from pydantic import BaseModel, Field


class PaginationMetadata(BaseModel):
    """Uniform pagination and truncation metadata block for read/inspection tools."""

    offset: int = Field(default=0, ge=0, description="Zero-based page offset")
    limit: int = Field(ge=1, description="Maximum items requested for this page")
    returned: int = Field(ge=0, description="Number of items returned in this page")
    total: int | None = Field(
        default=None, ge=0, description="Total available items if known"
    )
    has_more: bool = Field(
        default=False, description="Whether additional pages remain after this page"
    )
    truncated: bool = Field(
        default=False,
        description="Whether output was bounded by page limit, byte budget, scan cap, or cell char cap",
    )
    next_offset: int | None = Field(
        default=None, ge=0, description="Offset to pass for the next page, if any"
    )
    next_cursor: str | None = Field(
        default=None,
        description="Cursor or cell coordinate to continue reading, if any",
    )


class PaginatedReadResult(BaseModel):
    """Paginated worksheet data read result with truncation and continuation metadata."""

    data: list[list[Any]] = Field(description="2-D matrix of returned cell values")
    rows_returned: int = Field(ge=0, description="Number of rows returned in this page")
    total_rows: int = Field(ge=0, description="Total rows in the target range")
    has_more: bool = Field(
        default=False, description="Whether more rows remain after this page"
    )
    truncated: bool = Field(
        default=False,
        description="Whether the read was truncated by row limit, byte budget, or cell char cap",
    )
    next_offset: int | None = Field(
        default=None, ge=0, description="Next row offset to continue reading"
    )
    next_start_cell: str | None = Field(
        default=None, description="Next top-left cell coordinate to continue reading"
    )
    bytes_estimated: int = Field(
        default=0, ge=0, description="Estimated UTF-8 JSON bytes of returned data"
    )
    pagination: PaginationMetadata = Field(
        description="Uniform pagination metadata block"
    )


class PaginatedListResult(BaseModel):
    """Paginated directory listing result for Excel workbooks."""

    count: int = Field(ge=0, description="Number of files returned in this page")
    total_count: int = Field(ge=0, description="Total matching Excel files")
    files: list[dict[str, Any]] = Field(description="Page of file metadata entries")
    has_more: bool = Field(
        default=False, description="Whether more matching files remain"
    )
    truncated: bool = Field(
        default=False, description="Whether results were bounded by page limit"
    )
    next_offset: int | None = Field(
        default=None, ge=0, description="Offset for the next page of files"
    )
    pagination: PaginationMetadata = Field(
        description="Uniform pagination metadata block"
    )


class SheetOutline(BaseModel):
    """Structural outline of a single worksheet."""

    name: str = Field(description="Name of the worksheet")
    max_row: int = Field(description="Total number of populated rows")
    max_column: int = Field(description="Total number of populated columns")
    dimension: str = Field(description="Populated cell range (e.g., 'A1:H50')")
    headers: list[str] = Field(
        default_factory=list, description="Top row headers if present"
    )
    header_row: int = Field(
        default=1, description="Detected 1-indexed row number containing headers"
    )
    header_columns: dict[str, str] = Field(
        default_factory=dict,
        description="Mapping of column letters to header names when columns have gaps or do not start at column A",
    )
    has_formulas: bool = Field(
        default=False, description="Whether the sheet contains formulas"
    )
    formula_count: int = Field(
        default=0, description="Number of cells containing formulas"
    )
    warnings: list[str] = Field(
        default_factory=list, description="Non-fatal warnings or anomalies detected"
    )


class WorkbookOutline(BaseModel):
    """Lightweight structural summary of an entire Excel workbook."""

    filename: str = Field(description="Path to the Excel workbook file")
    sheet_count: int = Field(description="Total number of worksheets in the workbook")
    total_sheets: int = Field(
        default=0, description="Total number of worksheets in the workbook"
    )
    sheets: list[SheetOutline] = Field(description="List of sheet outlines")
    total_cells_populated: int = Field(
        default=0, description="Estimated count of non-empty cells"
    )
    warnings: list[str] = Field(
        default_factory=list,
        description="Non-fatal workbook-level warnings (e.g., sheet inspection cap)",
    )
    has_more: bool = Field(
        default=False, description="Whether more worksheets remain after this page"
    )
    truncated: bool = Field(
        default=False,
        description="Whether additional worksheets were omitted due to pagination",
    )
    next_sheet_offset: int | None = Field(
        default=None, ge=0, description="Next sheet_offset to continue inspecting"
    )
    pagination: PaginationMetadata | None = Field(
        default=None, description="Uniform pagination metadata block"
    )


class BuildWorkbookResult(BaseModel):
    """Result of single-pass workbook building."""

    filename: str = Field(description="Path to the created or updated workbook")
    sheets_created: list[str] = Field(description="Names of created worksheets")
    total_rows_inserted: int = Field(
        description="Total data rows inserted across all sheets"
    )
    preset_applied: str = Field(
        description="Visual design preset applied ('corporate', 'financial', etc.)"
    )
    charts_created: int = Field(default=0, description="Number of charts generated")
    warnings: list[str] = Field(
        default_factory=list,
        description="Non-fatal warnings (e.g. chart generation issues)",
    )
    message: str = Field(description="Status confirmation message")


class BatchWriteResult(BaseModel):
    """Result of batch data write operation."""

    filename: str = Field(description="Target workbook path")
    sheet_name: str = Field(description="Target worksheet name")
    range_written: str = Field(description="Cell range updated (e.g. 'B2:E20')")
    rows_affected: int = Field(description="Number of rows updated")
    columns_affected: int = Field(description="Number of columns updated")
    cells_updated: int = Field(description="Total cells updated")
