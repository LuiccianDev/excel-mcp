"""Write-only streaming worksheet helpers for single-pass workbook builds."""

from __future__ import annotations

from typing import Any

from openpyxl.cell import WriteOnlyCell

from excel_mcp.core.calculations import assert_safe_cell_value
from excel_mcp.core.ooxml_formulas import serialize_cell_value_for_ooxml
from excel_mcp.core.presets import (
    CompiledWorkbookStyles,
    apply_column_widths,
    measure_cell_text_width,
)
from excel_mcp.utils.cell_utils import get_column_letter


def record_col_width(col_widths: dict[int, int] | None, col_idx: int, val: Any) -> None:
    """Update tracked maximum display width for a 1-based column index."""
    if col_widths is None:
        return
    width = measure_cell_text_width(val)
    if width > col_widths.get(col_idx, -1):
        col_widths[col_idx] = width


def format_total_formula(
    agg_func: str, col_idx: int, data_start_row: int, data_end_row: int
) -> str:
    """Format an Excel aggregation formula for a single column range."""
    col_letter = get_column_letter(col_idx)
    cell_range = f"{col_letter}{data_start_row}:{col_letter}{data_end_row}"
    if agg_func == "SUBTOTAL":
        return f"=SUBTOTAL(9,{cell_range})"
    return f"={agg_func}({cell_range})"


def precompute_column_widths(
    headers: list[Any],
    rows: list[list[Any]],
    num_cols: int,
    total_map: dict[int, str] | None,
) -> dict[int, int]:
    """Precompute per-column max display widths prior to write-only row streaming."""
    col_widths: dict[int, int] = {}
    for col_idx, header_text in enumerate(headers, start=1):
        record_col_width(col_widths, col_idx, header_text)
    for row_values in rows:
        for col_idx, val in enumerate(row_values, start=1):
            record_col_width(col_widths, col_idx, val)
    if total_map is not None:
        record_col_width(col_widths, 1, "Total")
        for col_idx in range(2, num_cols + 1):
            record_col_width(
                col_widths, col_idx, "=SUM()" if (col_idx - 1) in total_map else None
            )
    return col_widths


def _set_write_only_dimension(
    ws: Any,
    headers: list[Any],
    rows: list[list[Any]],
    header_start_row: int,
    data_start_row: int,
    data_end_row: int,
    num_cols: int,
    has_totals: bool,
    has_title: bool,
) -> None:
    if has_totals:
        max_row = data_end_row + 1
    else:
        max_row = header_start_row if headers else (1 if has_title else 0)
        for idx in range(len(rows) - 1, -1, -1):
            if rows[idx]:
                max_row = data_start_row + idx
                break
    max_col = max(
        len(headers),
        max((len(r) for r in rows), default=0),
        num_cols if (has_totals or has_title) else 0,
    )
    if max_row > 0 and max_col > 0:
        dim_ref = f"A1:{get_column_letter(max_col)}{max_row}"

        def _calc_dim() -> str:
            return dim_ref

        ws.calculate_dimension = _calc_dim


def stream_write_only_sheet(
    ws: Any,
    *,
    title: str | None = None,
    headers: list[Any],
    rows: list[list[Any]],
    compiled: CompiledWorkbookStyles,
    currency_indices: set[int],
    numeric_indices: set[int],
    num_cols: int,
    total_map: dict[int, str] | None,
    freeze_panes: str | None,
    auto_filter: bool,
    auto_fit: bool,
) -> tuple[int, int]:
    """Stream optional title banner, headers, rows, and totals into a WriteOnlyWorksheet."""
    has_title = bool(title)
    header_start_row = 3 if has_title else 1
    data_start_row = header_start_row + (1 if headers else 0)
    data_end_row = data_start_row + len(rows) - 1

    _set_write_only_dimension(
        ws,
        headers,
        rows,
        header_start_row,
        data_start_row,
        data_end_row,
        num_cols,
        total_map is not None,
        has_title,
    )
    if auto_fit:
        apply_column_widths(
            ws, precompute_column_widths(headers, rows, num_cols, total_map)
        )
    if freeze_panes:
        ws.freeze_panes = freeze_panes
    if auto_filter and headers:
        filter_end_row = max(data_end_row, header_start_row)
        ws.auto_filter.ref = (
            f"A{header_start_row}:{get_column_letter(num_cols)}{filter_end_row}"
        )

    current_row = 1
    if has_title:
        assert_safe_cell_value(title, f"in sheet '{ws.title}' title banner")
        ws.merged_cells.ranges.add(f"A1:{get_column_letter(max(num_cols, 1))}1")
        ws.row_dimensions[1].height = 24
        banner_cell = WriteOnlyCell(ws, value=title)
        banner_cell._style = compiled.banner
        ws.append([banner_cell])
        ws.row_dimensions.pop(1, None)
        if headers or rows:
            ws.append([])
        current_row = 3
    if headers:
        ws.row_dimensions[current_row].height = 22
        header_style = compiled.header
        header_cells = []
        for col_idx, header_text in enumerate(headers, start=1):
            assert_safe_cell_value(
                header_text, f"in sheet '{ws.title}' header col {col_idx}"
            )
            cell = WriteOnlyCell(ws, value=header_text)
            cell._style = header_style
            header_cells.append(cell)
        ws.append(header_cells)
        ws.row_dimensions.pop(current_row, None)
        current_row += 1

    for r_idx, row_values in enumerate(rows, start=1):
        ws.row_dimensions[current_row].height = 20
        is_even = r_idx % 2 == 0
        txt_style = compiled.even_text if is_even else compiled.odd_text
        num_style = compiled.even_numeric if is_even else compiled.odd_numeric
        cur_style = compiled.even_currency if is_even else compiled.odd_currency
        row_cells = []
        for col_idx, val in enumerate(row_values, start=1):
            assert_safe_cell_value(
                val, f"in sheet '{ws.title}' row {current_row} col {col_idx}"
            )
            cell = WriteOnlyCell(ws, value=serialize_cell_value_for_ooxml(val))
            zero_idx = col_idx - 1
            if zero_idx in currency_indices:
                cell._style = cur_style
            elif (zero_idx in numeric_indices) or isinstance(val, int | float):
                cell._style = num_style
            else:
                cell._style = txt_style
            row_cells.append(cell)
        ws.append(row_cells)
        ws.row_dimensions.pop(current_row, None)
        current_row += 1

    if total_map is not None:
        ws.row_dimensions[current_row].height = 22
        first_cell = WriteOnlyCell(ws, value="Total")
        first_cell._style = compiled.total_text
        total_cells = [first_cell]
        for col_idx in range(2, num_cols + 1):
            zero_idx = col_idx - 1
            agg_func = total_map.get(zero_idx)
            val = (
                format_total_formula(agg_func, col_idx, data_start_row, data_end_row)
                if agg_func is not None
                else None
            )
            cell = WriteOnlyCell(ws, value=serialize_cell_value_for_ooxml(val))
            cell._style = compiled.total_style(
                is_numeric=agg_func is not None,
                is_currency=(zero_idx in currency_indices) and (agg_func is not None),
            )
            total_cells.append(cell)
        ws.append(total_cells)
        ws.row_dimensions.pop(current_row, None)

    return header_start_row, data_end_row
