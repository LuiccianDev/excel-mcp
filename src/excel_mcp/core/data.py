"""Core functionality for reading, writing, and validating Excel data ranges."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Literal, overload

from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.core._data_bounds import (
    MAX_READ_CELLS,
    MAX_USED_RANGE_SCAN_COLS as MAX_USED_RANGE_SCAN_COLS,
    MAX_USED_RANGE_SCAN_ROWS as MAX_USED_RANGE_SCAN_ROWS,
    PREVIEW_MAX_ROWS,
    _get_used_range as _get_used_range,
    _parse_cell_reference,
    _resolve_read_bounds,
    _resolve_read_bounds_for_pagination,
    _trim_trailing_nones,
    resolve_worksheet_dimensions as resolve_worksheet_dimensions,
    validate_range_bounds as validate_range_bounds,
    validate_range_in_sheet_operation as validate_range_in_sheet_operation,
)
from excel_mcp.core._io import resolve_sheet, workbook_session
from excel_mcp.core._read_backend import open_read_workbook
from excel_mcp.core.calculations import FormulaSecurityError, assert_safe_cell_value
from excel_mcp.core.ooxml_formulas import serialize_cell_value_for_ooxml
from excel_mcp.exceptions.exception_core import (
    DataError,
    InvalidCellReferenceError,
    InvalidDataError,
    RangeError,
    SheetError,
    SheetNotFoundError,
    ValidationError,
    WorkbookError,
)
from excel_mcp.models.response_models import (
    BatchWriteResult,
    PaginatedReadResult,
    PaginationMetadata,
)
from excel_mcp.utils.cell_utils import (
    assert_range_cell_limit,
    get_column_letter,
)
from excel_mcp.utils.limits import (
    MAX_WRITE_CELLS,
    MAX_WRITE_ROWS,
    validate_matrix_write_budget,
)
from excel_mcp.utils.pagination import (
    DEFAULT_MAX_CELL_CHARS,
    DEFAULT_READ_LIMIT,
    DEFAULT_READ_MAX_BYTES,
    MAX_READ_BYTES,
    MAX_READ_LIMIT,
    estimate_json_bytes,
    truncate_text,
    validate_limit,
    validate_max_bytes,
    validate_max_chars,
    validate_offset,
)

CellValue = Any
RowData = list[CellValue]
SheetData = list[RowData]
CellRange = str


def _read_paginated_rows(
    ws: Worksheet,
    start_row: int,
    start_col: int,
    effective_end_row: int,
    effective_end_col: int,
    *,
    trim_trailing_cols: bool,
    offset: int,
    limit: int,
    max_cell_chars: int | None,
    max_bytes: int,
) -> PaginatedReadResult:
    """Iterate rows with early stop on row limit and byte budget."""
    total_rows = max(0, effective_end_row - start_row + 1)
    page_start_row = start_row + offset
    data: SheetData = []
    bytes_used = 0
    cell_truncated = False
    byte_budget_hit = False
    max_non_empty_col = 0
    last_returned_row = page_start_row - 1
    page_max_row = min(effective_end_row, page_start_row + limit - 1)

    if page_start_row <= effective_end_row and effective_end_col >= start_col:
        assert_range_cell_limit(
            page_start_row,
            start_col,
            page_max_row,
            effective_end_col,
            MAX_READ_CELLS,
            RangeError,
            label="reading",
        )
        for r_idx, row in enumerate(
            ws.iter_rows(
                min_row=page_start_row,
                max_row=page_max_row,
                min_col=start_col,
                max_col=effective_end_col,
                values_only=True,
            ),
            start=page_start_row,
        ):
            if not any(v is not None for v in row):
                continue
            row_values: RowData = []
            row_last_col = 0
            for rel_idx, val in enumerate(row, start=1):
                raw_val = val.text if isinstance(val, ArrayFormula) else val
                clipped, was_clipped = truncate_text(raw_val, max_cell_chars)
                if was_clipped:
                    cell_truncated = True
                if clipped is not None:
                    row_last_col = rel_idx
                row_values.append(clipped)

            row_for_size = (
                row_values[:row_last_col] if trim_trailing_cols else row_values
            )
            row_bytes = estimate_json_bytes(row_for_size)
            if data and bytes_used + row_bytes > max_bytes:
                byte_budget_hit = True
                break

            data.append(row_values)
            bytes_used += row_bytes
            last_returned_row = r_idx
            if row_last_col > max_non_empty_col:
                max_non_empty_col = row_last_col

        if trim_trailing_cols and max_non_empty_col > 0:
            data = [r[:max_non_empty_col] for r in data]

        next_row = (last_returned_row + 1) if byte_budget_hit else (page_max_row + 1)
        has_more = next_row <= effective_end_row
    else:
        next_row = page_start_row
        has_more = False

    next_offset = (next_row - start_row) if has_more else None
    next_start_cell = f"{get_column_letter(start_col)}{next_row}" if has_more else None
    truncated = has_more or byte_budget_hit or cell_truncated
    pagination = PaginationMetadata(
        offset=offset,
        limit=limit,
        returned=len(data),
        total=total_rows,
        has_more=has_more,
        truncated=truncated,
        next_offset=next_offset,
        next_cursor=next_start_cell,
    )
    return PaginatedReadResult(
        data=data,
        rows_returned=len(data),
        total_rows=total_rows,
        has_more=has_more,
        truncated=truncated,
        next_offset=next_offset,
        next_start_cell=next_start_cell,
        bytes_estimated=bytes_used,
        pagination=pagination,
    )


def read_excel_range_structured(
    filename: Path | str,
    sheet_name: str,
    start_cell: str = "A1",
    end_cell: str | None = None,
    preview_only: bool = False,
    include_formulas: bool = False,
    include_empty_rows: bool = False,
) -> dict[str, Any]:
    """Read a range of data from an Excel worksheet with 1-based row indices and metadata."""
    if not sheet_name:
        raise SheetNotFoundError(f"Sheet '{sheet_name}' not found")

    path = Path(filename).resolve()

    try:
        with open_read_workbook(
            path, include_formulas=include_formulas, streaming_read=True
        ) as wb:
            ws = resolve_sheet(wb, sheet_name)
            (
                start_row,
                start_col,
                effective_end_row,
                effective_end_col,
                range_str,
            ) = _resolve_read_bounds(ws, start_cell, end_cell, preview_only)

            rows: list[dict[str, Any]] = []
            has_populated_cells = False
            if effective_end_row >= start_row and effective_end_col >= start_col:
                assert_range_cell_limit(
                    start_row,
                    start_col,
                    effective_end_row,
                    effective_end_col,
                    MAX_READ_CELLS,
                    RangeError,
                    label="reading",
                )
                for row_idx, row in enumerate(
                    ws.iter_rows(
                        min_row=start_row,
                        max_row=effective_end_row,
                        min_col=start_col,
                        max_col=effective_end_col,
                        values_only=True,
                    ),
                    start=start_row,
                ):
                    trimmed = _trim_trailing_nones(row)
                    if trimmed:
                        has_populated_cells = True
                        rows.append({"row": row_idx, "values": trimmed})
                    elif include_empty_rows:
                        rows.append({"row": row_idx, "values": []})

            return {
                "rows": rows,
                "range": range_str,
                "start_col": get_column_letter(start_col),
                "row_count": len(rows),
                "empty": not has_populated_cells,
            }

    except Exception as e:
        if not isinstance(
            e,
            FileNotFoundError
            | SheetNotFoundError
            | InvalidCellReferenceError
            | DataError
            | RangeError
            | ValidationError,
        ):
            raise DataError(f"Failed to read Excel range: {e}") from e
        raise


@overload
def read_excel_range(
    filename: Path | str,
    sheet_name: str,
    start_cell: str = "A1",
    end_cell: str | None = None,
    preview_only: bool = False,
    *,
    offset: int = 0,
    limit: int | None = None,
    max_cell_chars: int | None = None,
    max_bytes: int | None = None,
    include_formulas: bool = False,
    return_metadata: Literal[False] = False,
) -> SheetData: ...


@overload
def read_excel_range(
    filename: Path | str,
    sheet_name: str,
    start_cell: str = "A1",
    end_cell: str | None = None,
    preview_only: bool = False,
    *,
    offset: int = 0,
    limit: int | None = None,
    max_cell_chars: int | None = None,
    max_bytes: int | None = None,
    include_formulas: bool = False,
    return_metadata: Literal[True],
) -> PaginatedReadResult: ...


def read_excel_range(
    filename: Path | str,
    sheet_name: str,
    start_cell: str = "A1",
    end_cell: str | None = None,
    preview_only: bool = False,
    *,
    offset: int = 0,
    limit: int | None = None,
    max_cell_chars: int | None = None,
    max_bytes: int | None = None,
    include_formulas: bool = False,
    return_metadata: bool = False,
) -> SheetData | PaginatedReadResult:
    """Read a range of data from an Excel worksheet with optional pagination and budgets."""
    if not sheet_name:
        raise SheetNotFoundError(f"Sheet '{sheet_name}' not found")

    validated_offset = validate_offset(offset)
    default_limit = PREVIEW_MAX_ROWS if preview_only else DEFAULT_READ_LIMIT
    validated_limit = validate_limit(
        limit, default=default_limit, maximum=MAX_READ_LIMIT
    )
    if preview_only:
        validated_limit = min(validated_limit, PREVIEW_MAX_ROWS)
    validated_chars = validate_max_chars(max_cell_chars, default=DEFAULT_MAX_CELL_CHARS)
    validated_bytes = validate_max_bytes(
        max_bytes, default=DEFAULT_READ_MAX_BYTES, maximum=MAX_READ_BYTES
    )

    path = Path(filename).resolve()
    try:
        with open_read_workbook(
            path, include_formulas=include_formulas, streaming_read=True
        ) as wb:
            ws = resolve_sheet(wb, sheet_name)
            if ":" in start_cell and end_cell is None:
                start_cell, end_cell = start_cell.split(":", 1)
            start_row, start_col = _parse_cell_reference(start_cell)
            effective_end_row, effective_end_col = _resolve_read_bounds_for_pagination(
                ws,
                start_row,
                start_col,
                end_cell,
                enforce_full_range_limit=(limit is None and not preview_only),
            )
            paginated = _read_paginated_rows(
                ws,
                start_row,
                start_col,
                effective_end_row,
                effective_end_col,
                trim_trailing_cols=(end_cell is None),
                offset=validated_offset,
                limit=validated_limit,
                max_cell_chars=validated_chars,
                max_bytes=validated_bytes,
            )
            return paginated if return_metadata else paginated.data
    except Exception as e:
        if not isinstance(
            e,
            FileNotFoundError
            | SheetNotFoundError
            | InvalidCellReferenceError
            | DataError
            | RangeError
            | ValidationError,
        ):
            raise DataError(f"Failed to read Excel range: {e}") from e
        raise


def _write_data_to_worksheet(
    worksheet: Worksheet,
    data: SheetData,
    start_row: int,
    start_col: int,
    *,
    skip_none: bool = True,
    error_cls: type[Exception] = InvalidDataError,
) -> int:
    """Write a 2D data matrix into a worksheet starting at (start_row, start_col)."""
    validate_matrix_write_budget(
        data,
        start_row=start_row,
        start_col=start_col,
        max_rows=MAX_WRITE_ROWS,
        max_cells=MAX_WRITE_CELLS,
        error_cls=error_cls,
        label="write",
    )
    cells_written = 0
    for row_idx, row_data in enumerate(data):
        for col_idx, value in enumerate(row_data):
            if skip_none and value is None:
                continue
            assert_safe_cell_value(
                value, f"at row offset {row_idx}, col offset {col_idx}"
            )
            worksheet.cell(
                row=start_row + row_idx,
                column=start_col + col_idx,
                value=serialize_cell_value_for_ooxml(value),
            )
            cells_written += 1
    return cells_written


def batch_write_matrix(
    filename: str,
    sheet_name: str | None,
    start_cell: str,
    data_matrix: list[list[Any]],
) -> BatchWriteResult:
    """Write a 2D matrix of values into a sheet starting from a given cell in one atomic pass."""
    if not data_matrix or max((len(r) for r in data_matrix), default=0) == 0:
        raise InvalidDataError(
            "No data provided to write; data_matrix must contain at least one non-empty row."
        )

    start_row, start_col = _parse_cell_reference(start_cell)
    rows_affected, cols_affected, _ = validate_matrix_write_budget(
        data_matrix,
        start_row=start_row,
        start_col=start_col,
        max_rows=MAX_WRITE_ROWS,
        max_cells=MAX_WRITE_CELLS,
        error_cls=ValidationError,
        label="batch write",
    )

    with workbook_session(filename, mode="edit") as wb:
        ws = resolve_sheet(wb, sheet_name)
        total_cells = _write_data_to_worksheet(
            ws,
            data_matrix,
            start_row,
            start_col,
            skip_none=False,
            error_cls=ValidationError,
        )
        title = ws.title

    end_cell = (
        f"{get_column_letter(start_col + max(cols_affected - 1, 0))}"
        f"{start_row + max(rows_affected - 1, 0)}"
    )
    return BatchWriteResult(
        filename=filename,
        sheet_name=title,
        range_written=f"{start_cell}:{end_cell}",
        rows_affected=rows_affected,
        columns_affected=cols_affected,
        cells_updated=total_cells,
    )


def write_data(
    filename: str | Path,
    sheet_name: str | None,
    data: SheetData | None,
    start_cell: str = "A1",
) -> dict[str, str]:
    """Write a 2D data matrix to an Excel worksheet."""
    if not data:
        raise InvalidDataError("No data provided to write")

    path = Path(filename).resolve()
    try:
        start_row, start_col = _parse_cell_reference(start_cell)
        validate_matrix_write_budget(
            data,
            start_row=start_row,
            start_col=start_col,
            max_rows=MAX_WRITE_ROWS,
            max_cells=MAX_WRITE_CELLS,
            error_cls=InvalidDataError,
            label="write",
        )

        with workbook_session(
            path,
            mode="upsert",
            initial_sheet=sheet_name or "Sheet1",
        ) as wb:
            try:
                ws = resolve_sheet(wb, sheet_name or None, create_if_missing=True)
            except Exception as e:
                raise SheetError(f"Failed to access worksheet: {e}") from e

            _write_data_to_worksheet(
                ws, data, start_row, start_col, error_cls=InvalidDataError
            )
            title = ws.title

        return {
            "status": "success",
            "message": f"Data written to {title}",
            "active_sheet": title,
            "filepath": str(path),
        }

    except Exception as e:
        if not isinstance(
            e,
            InvalidDataError
            | InvalidCellReferenceError
            | ValidationError
            | SheetError
            | WorkbookError
            | FormulaSecurityError,
        ):
            raise WorkbookError(f"Failed to write data: {e}") from e
        raise
