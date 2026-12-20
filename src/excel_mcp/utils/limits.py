"""Centralized pre-flight budget and coordinate validators."""

from __future__ import annotations

from collections.abc import Sequence
from typing import Any, Final

from excel_mcp.utils.cell_utils import MAX_EXCEL_COLS, MAX_EXCEL_ROWS

MAX_WORKBOOK_SHEETS: Final[int] = 100
MAX_OUTLINE_SHEETS: Final[int] = 100
MAX_WRITE_ROWS: Final[int] = 100_000
MAX_WRITE_CELLS: Final[int] = 250_000
MAX_SHIFT_CELLS: Final[int] = 250_000
MAX_PIVOT_CELLS: Final[int] = 250_000
MAX_CHART_SERIES: Final[int] = 100


def validate_sheet_count(
    sheet_count: int,
    max_sheets: int = MAX_WORKBOOK_SHEETS,
    error_cls: type[Exception] = ValueError,
    label: str = "workbook",
) -> int:
    """Validate that a worksheet count does not exceed ``max_sheets``."""
    if sheet_count > max_sheets:
        raise error_cls(
            f"Sheet count ({sheet_count}) exceeds maximum allowed for {label} ({max_sheets})."
        )
    return sheet_count


def validate_excel_coordinates(
    end_row: int,
    end_col: int,
    error_cls: type[Exception] = ValueError,
    label: str = "operation",
) -> None:
    """Validate that 1-based end coordinates fit within Excel worksheet bounds."""
    if end_row > MAX_EXCEL_ROWS:
        raise error_cls(
            f"Target end row ({end_row}) for {label} exceeds Excel row limit ({MAX_EXCEL_ROWS})."
        )
    if end_col > MAX_EXCEL_COLS:
        raise error_cls(
            f"Target end column ({end_col}) for {label} exceeds Excel column limit ({MAX_EXCEL_COLS})."
        )


def validate_cell_budget(
    cell_count: int,
    max_cells: int,
    error_cls: type[Exception] = ValueError,
    label: str = "operation",
) -> int:
    """Validate that a cell count does not exceed ``max_cells``."""
    if cell_count > max_cells:
        raise error_cls(
            f"Cell count ({cell_count}) exceeds maximum allowed for {label} ({max_cells})."
        )
    return cell_count


def validate_matrix_write_budget(
    data: Sequence[Sequence[Any]],
    start_row: int = 1,
    start_col: int = 1,
    *,
    max_rows: int = MAX_WRITE_ROWS,
    max_cells: int = MAX_WRITE_CELLS,
    extra_rows: int = 0,
    min_cols: int = 0,
    error_cls: type[Exception] = ValueError,
    label: str = "write",
) -> tuple[int, int, int]:
    """Validate row count, cell budget, and Excel bounds for a 2D write matrix.

    Returns ``(row_count, max_row_len, total_cells)``.
    """
    row_count = len(data)
    if row_count > max_rows:
        raise error_cls(
            f"Row count ({row_count}) exceeds maximum allowed for {label} ({max_rows})."
        )

    max_row_len = 0
    total_cells = 0
    for row in data:
        row_len = len(row)
        if row_len > max_row_len:
            max_row_len = row_len
        total_cells += row_len

    effective_cols = max(max_row_len, min_cols)
    total_span_rows = row_count + extra_rows
    end_row = start_row + total_span_rows - 1 if total_span_rows > 0 else start_row
    end_col = start_col + effective_cols - 1 if effective_cols > 0 else start_col
    validate_excel_coordinates(end_row, end_col, error_cls=error_cls, label=label)
    validate_cell_budget(total_cells, max_cells, error_cls=error_cls, label=label)

    return row_count, max_row_len, total_cells


def validate_pivot_budget(
    row_combo_count: int,
    col_combo_count: int,
    row_field_count: int,
    col_field_count: int,
    value_field_count: int,
    *,
    max_cells: int = MAX_PIVOT_CELLS,
    error_cls: type[Exception] = ValueError,
) -> tuple[int, int]:
    """Compute and validate pivot output dimensions before allocating headers."""
    total_rows = row_combo_count + 1
    col_header_count = (
        col_combo_count * value_field_count
        if col_field_count > 0
        else value_field_count
    )
    total_cols = row_field_count + col_header_count
    validate_excel_coordinates(
        total_rows, total_cols, error_cls=error_cls, label="pivot output"
    )
    total_cells = total_rows * total_cols
    if total_cells > max_cells:
        raise error_cls(
            f"Pivot output ({total_cells} cells) exceeds maximum allowed ({max_cells})."
        )
    return total_rows, total_cols


def validate_chart_series_count(
    series_count: int,
    max_series: int = MAX_CHART_SERIES,
    error_cls: type[Exception] = ValueError,
    chart_type: str = "chart",
) -> int:
    """Validate that the number of chart series does not exceed ``max_series``."""
    if series_count > max_series:
        raise error_cls(
            f"Chart series count ({series_count}) exceeds maximum allowed for {chart_type} ({max_series})."
        )
    return series_count
