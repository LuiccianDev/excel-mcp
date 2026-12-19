"""Pydantic response models for Excel MCP Server.

These models provide structured, typed outputs and a unified ``ToolResponse[T]``
envelope for all MCP tools in both ``full`` and ``compound`` modes.
"""

from __future__ import annotations

from typing import Any, Generic, Literal, TypeAlias, TypeVar

from pydantic import BaseModel, Field

T = TypeVar("T")


class ToolErrorDetail(BaseModel):
    """Structured error metadata attached to failed tool responses."""

    error_type: str = Field(description="Exception class or error category name")
    operation: str | None = Field(
        default=None, description="Tool or operation name where the error occurred"
    )
    filename: str | None = Field(
        default=None, description="Target workbook path if applicable"
    )
    available_actions: list[str] | None = Field(
        default=None,
        description="Valid action names when an unknown compound action is requested",
    )
    accepted_parameters: list[str] | None = Field(
        default=None,
        description="Accepted parameter names when compound parameter validation fails",
    )


class ToolResponse(BaseModel, Generic[T]):
    """Unified response envelope returned by every Excel MCP tool."""

    status: Literal["success", "error"] = Field(
        description="Execution outcome status ('success' or 'error')"
    )
    data: T | None = Field(
        default=None, description="Typed operation payload on success"
    )
    message: str | None = Field(
        default=None, description="Human-readable status or error message"
    )
    error: ToolErrorDetail | None = Field(
        default=None, description="Structured error details on failure"
    )


# ---------------------------------------------------------------------------
# Batch & Single-Pass Models
# ---------------------------------------------------------------------------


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
    sheets: list[SheetOutline] = Field(description="List of sheet outlines")
    total_cells_populated: int = Field(
        default=0, description="Estimated count of non-empty cells"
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


# ---------------------------------------------------------------------------
# Workbook Management Models
# ---------------------------------------------------------------------------


class WorkbookCreatedResult(BaseModel):
    """Result of creating a new Excel workbook."""

    filepath: str = Field(description="Resolved path to the created workbook")
    active_sheet: str = Field(description="Name of the initial active worksheet")


class ExcelFileEntry(BaseModel):
    """Metadata for a single .xlsx file in an allowed directory."""

    filename: str = Field(description="Workbook file name")
    size_bytes: int = Field(description="File size in bytes")
    size_kb: float = Field(description="File size in kilobytes")
    modified: float = Field(description="Last modified POSIX timestamp")
    path: str = Field(description="Full path to the workbook")


class DocumentListResult(BaseModel):
    """Result of listing available Excel documents."""

    count: int = Field(description="Total number of Excel documents found")
    files: list[ExcelFileEntry] = Field(
        default_factory=list, description="Metadata entries for discovered .xlsx files"
    )


class WorkbookMetadataResult(BaseModel):
    """Metadata summary for an Excel workbook."""

    filename: str = Field(description="Workbook file name")
    sheets: list[str] = Field(description="Ordered list of worksheet names")
    size: int = Field(description="File size in bytes")
    modified: float = Field(description="Last modified POSIX timestamp")
    used_ranges: dict[str, str] | None = Field(
        default=None, description="Optional map of worksheet names to used A1 ranges"
    )


class WorksheetCreatedResult(BaseModel):
    """Result of adding a worksheet to a workbook."""

    filepath: str = Field(description="Resolved path to the workbook")
    sheet_name: str = Field(description="Name of the created worksheet")
    active_sheet: str | None = Field(
        default=None, description="Active worksheet name if a new workbook was created"
    )


class WorksheetOperationResult(BaseModel):
    """Result of copying, deleting, or renaming a worksheet."""

    sheet_name: str = Field(description="Affected or resulting worksheet name")
    source_sheet: str | None = Field(
        default=None, description="Source or previous worksheet name when applicable"
    )
    target_sheet: str | None = Field(
        default=None, description="Destination or new worksheet name when applicable"
    )


# ---------------------------------------------------------------------------
# Data & Analysis Models
# ---------------------------------------------------------------------------


class ReadDataResult(BaseModel):
    """Tabular cell data read from a worksheet range."""

    sheet_name: str = Field(description="Worksheet read from")
    rows: list[list[Any]] = Field(description="2D matrix of cell values")
    row_count: int = Field(description="Number of rows returned")


class WriteDataResult(BaseModel):
    """Result of writing tabular data to a worksheet."""

    filepath: str = Field(description="Resolved path to the workbook")
    active_sheet: str = Field(description="Worksheet written to")


class AppendRowsResult(BaseModel):
    """Result of appending rows below existing worksheet data."""

    sheet_name: str = Field(description="Target worksheet name")
    rows_appended: int = Field(description="Number of rows appended")
    start_row: int | None = Field(
        default=None, description="1-based starting row of appended data"
    )
    end_row: int | None = Field(
        default=None, description="1-based ending row of appended data"
    )


class RangeOperationResult(BaseModel):
    """Result of a cell range mutation (copy, delete, merge, unmerge, format)."""

    sheet_name: str = Field(description="Target worksheet name")
    range: str = Field(description="Cell range affected in A1 notation")
    target_sheet: str | None = Field(
        default=None, description="Destination worksheet for cross-sheet operations"
    )
    target_start: str | None = Field(
        default=None, description="Destination top-left cell for copy operations"
    )
    shift_direction: str | None = Field(
        default=None, description="Cell shift direction for range deletions"
    )


class DimensionMutationResult(BaseModel):
    """Result of inserting or deleting worksheet rows or columns."""

    sheet_name: str = Field(description="Target worksheet name")
    dimension: Literal["row", "column"] = Field(description="Mutated axis")
    index: int = Field(description="1-based index where the mutation started")
    amount: int = Field(description="Number of rows or columns mutated")
    action: Literal["insert", "delete"] = Field(description="Mutation action performed")


class SortRangeResult(BaseModel):
    """Result of sorting a worksheet range in place."""

    sheet_name: str = Field(description="Target worksheet name")
    range: str = Field(description="Sorted cell range in A1 notation")
    sorted_rows: int = Field(description="Number of data rows sorted")
    key_column: int | str | None = Field(
        default=None, description="Column index, letter, or header used as sort key"
    )
    ascending: bool | None = Field(
        default=None, description="Whether sorting was performed in ascending order"
    )


class DataDimensions(BaseModel):
    """Populated dimensions of a worksheet."""

    max_row: int = Field(description="Maximum populated row index")
    max_col: int = Field(description="Maximum populated column index")
    max_col_letter: str = Field(description="Maximum populated column letter")


class RangeValidationResult(BaseModel):
    """Result of validating a cell range against worksheet bounds."""

    valid: bool = Field(description="Whether the specified range is valid")
    range: str = Field(description="Normalized target range")
    data_range: str = Field(description="Populated data range of the worksheet")
    extends_beyond_data: bool = Field(
        description="Whether the range extends beyond populated cells"
    )
    data_dimensions: DataDimensions = Field(description="Populated sheet dimensions")


class CellMatch(BaseModel):
    """Single cell match returned by cell search."""

    sheet: str = Field(description="Worksheet name containing the match")
    cell: str = Field(description="Cell coordinate in A1 notation")
    value: Any = Field(description="Matched cell value")
    is_formula: bool = Field(description="Whether the cell value is a formula")
    data_type: str = Field(description="openpyxl cell data type code")


class FindCellsResult(BaseModel):
    """Result of searching cells across a workbook."""

    total_matches: int = Field(description="Number of matching cells returned")
    matches: list[CellMatch] = Field(
        default_factory=list, description="Matching cell entries"
    )
    limit_reached: bool = Field(description="Whether the search stopped at max_results")
    scan_truncated: bool = Field(
        default=False,
        description="Whether scanning stopped due to safety cell scan limits",
    )


class ColumnProfile(BaseModel):
    """Statistical profile for a single worksheet column."""

    column: str = Field(description="Column letter")
    header: str = Field(description="Column header or fallback label")
    detected_type: str = Field(description="Detected predominant data type")
    non_null_count: int = Field(description="Count of non-empty values sampled")
    null_count: int = Field(description="Count of empty values sampled")
    samples: list[str] = Field(
        default_factory=list, description="Distinct sample values"
    )
    min: int | float | None = Field(
        default=None, description="Minimum numeric value if applicable"
    )
    max: int | float | None = Field(
        default=None, description="Maximum numeric value if applicable"
    )


class ProfileSheetResult(BaseModel):
    """Column-level statistical profile of a worksheet."""

    sheet_name: str = Field(description="Profiled worksheet name")
    total_columns: int = Field(description="Number of columns profiled")
    sampled_data_rows: int = Field(default=0, description="Number of data rows sampled")
    total_rows: int | None = Field(
        default=None, description="Total rows reported for empty sheets"
    )
    sampled_rows: int | None = Field(
        default=None, description="Sampled rows reported for empty sheets"
    )
    columns: list[ColumnProfile] = Field(
        default_factory=list, description="Per-column statistical summaries"
    )
    scan_truncated: bool = Field(
        default=False, description="Whether row scanning was capped by safety limits"
    )
    columns_truncated: bool = Field(
        default=False, description="Whether column count was capped by safety limits"
    )


# ---------------------------------------------------------------------------
# Formatting, Validation, Protection & Page Setup Models
# ---------------------------------------------------------------------------


class FormatSheetResult(BaseModel):
    """Result of updating worksheet-level display properties."""

    sheet_name: str = Field(description="Target worksheet name")
    properties_updated: dict[str, Any] = Field(
        default_factory=dict, description="Applied worksheet property values"
    )


class CreateTableResult(BaseModel):
    """Result of creating a native Excel Table."""

    sheet_name: str = Field(description="Target worksheet name")
    table_name: str = Field(description="Created table name")
    range: str = Field(description="Table range in A1 notation")
    style: str = Field(description="Applied built-in table style name")


class DataValidationResult(BaseModel):
    """Result of attaching a data validation rule to a worksheet range."""

    sheet: str = Field(description="Target worksheet name")
    range: str = Field(description="Validated cell range in A1 notation")
    validation_type: str = Field(description="Validation rule type")
    operator: str | None = Field(
        default=None, description="Comparison operator when applicable"
    )


class ProtectSheetResult(BaseModel):
    """Result of enabling or disabling worksheet protection."""

    sheet: str = Field(description="Target worksheet name")
    protected: bool = Field(description="Whether worksheet protection is enabled")
    password_protected: bool = Field(
        description="Whether a protection password is active"
    )


class PageSetupResult(BaseModel):
    """Result of configuring worksheet print layout settings."""

    sheet: str = Field(description="Target worksheet name")
    orientation: str = Field(description="Page orientation ('portrait' or 'landscape')")
    paper_size: str = Field(description="Configured paper size name")
    fit_to_page: bool = Field(description="Whether fit-to-page scaling is enabled")
    print_area: str | None = Field(
        default=None, description="Configured print area if set"
    )
    print_title_rows: str | None = Field(
        default=None, description="Repeating title rows if set"
    )
    has_header: bool = Field(description="Whether a centered header was set")
    has_footer: bool = Field(description="Whether a centered footer was set")
    center_horizontally: bool = Field(
        description="Whether horizontal print centering is enabled"
    )


# ---------------------------------------------------------------------------
# Formula & Analytics Models
# ---------------------------------------------------------------------------


class FormulaValidationResult(BaseModel):
    """Result of validating an Excel formula without writing it."""

    valid: bool = Field(
        description="Whether the formula syntax and security checks passed"
    )
    cell: str = Field(description="Target cell reference")
    formula: str = Field(description="Validated formula string")


class ApplyFormulaResult(BaseModel):
    """Result of applying a validated formula to a cell."""

    cell: str = Field(description="Target cell coordinate")
    formula: str = Field(description="Applied normalized formula string")


class ChartResult(BaseModel):
    """Result of creating a native Excel chart."""

    type: str = Field(description="Chart type created")
    location: str = Field(description="Anchor cell coordinate for the chart")
    data_range: str = Field(description="Source data range used for the chart")


class PivotTableResult(BaseModel):
    """Result of creating a pivot summary table."""

    source_range: str = Field(description="Source data range")
    pivot_sheet: str = Field(
        description="Worksheet where the pivot summary was written"
    )
    rows: list[str] = Field(description="Row grouping fields")
    columns: list[str] = Field(description="Column grouping fields")
    values: list[str] = Field(description="Aggregated value fields")
    aggregation: str = Field(description="Aggregation function applied")


# ---------------------------------------------------------------------------
# Compound Tool Group Payload Unions
# ---------------------------------------------------------------------------

WorkbookActionData: TypeAlias = (
    WorkbookCreatedResult
    | DocumentListResult
    | WorkbookMetadataResult
    | WorksheetCreatedResult
    | WorksheetOperationResult
)

DataActionData: TypeAlias = (
    ReadDataResult
    | WriteDataResult
    | AppendRowsResult
    | RangeOperationResult
    | DimensionMutationResult
    | SortRangeResult
    | RangeValidationResult
    | FindCellsResult
    | ProfileSheetResult
)

FormatActionData: TypeAlias = (
    RangeOperationResult
    | FormatSheetResult
    | CreateTableResult
    | DataValidationResult
    | ProtectSheetResult
    | PageSetupResult
)

FormulaActionData: TypeAlias = FormulaValidationResult | ApplyFormulaResult

AnalyticsActionData: TypeAlias = ChartResult | PivotTableResult
