"""Core worksheet and cell-range manipulation operations."""

from __future__ import annotations

from copy import copy
from typing import Any, Final, Literal

from openpyxl.styles import Alignment, Border, Font, GradientFill, PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.core._defined_names import (
    sync_defined_names_on_delete,
    sync_defined_names_on_rename,
)
from excel_mcp.core._io import resolve_sheet, validate_sheet_name, workbook_session
from excel_mcp.core.calculations import assert_safe_cell_value
from excel_mcp.core.references import (
    rewrite_workbook_sheet_rename,
    translate_cell_formula,
)
from excel_mcp.exceptions.exception_core import (
    RangeError,
    SheetExistsError,
    ValidationError,
)
from excel_mcp.utils.cell_utils import (
    MAX_EXCEL_COLS,
    MAX_EXCEL_ROWS,
    format_range_string,
    parse_bounded_range,
    parse_cell_range,
)
from excel_mcp.utils.limits import MAX_SHIFT_CELLS, validate_cell_budget

MAX_RANGE_CELLS: Final[int] = 250_000
MAX_MERGE_CELLS: Final[int] = 100_000

ShiftDirection = Literal["up", "left"]
_DEFAULT_FONT: Final[Font] = Font()
_DEFAULT_BORDER: Final[Border] = Border()
_DEFAULT_FILL: Final[PatternFill] = PatternFill()
_DEFAULT_ALIGNMENT: Final[Alignment] = Alignment()
_DEFAULT_NUMBER_FORMAT: Final[str] = "General"

_CellSnapshot = tuple[
    Any,
    Font | None,
    Border | None,
    PatternFill | GradientFill | None,
    Alignment | None,
    str | None,
]
_EMPTY_SNAPSHOT: Final[_CellSnapshot] = (None, None, None, None, None, None)


def _reset_cell_style(cell: Any) -> None:
    if cell.has_style:
        cell.font = _DEFAULT_FONT
        cell.border = _DEFAULT_BORDER
        cell.fill = _DEFAULT_FILL
        cell.alignment = _DEFAULT_ALIGNMENT
        cell.number_format = _DEFAULT_NUMBER_FORMAT


def _snapshot_cell(cell: Any) -> _CellSnapshot:
    if not cell.has_style:
        return (cell.value, None, None, None, None, None)
    return (
        cell.value,
        copy(cell.font) if cell.font else None,
        copy(cell.border) if cell.border else None,
        copy(cell.fill) if cell.fill else None,
        copy(cell.alignment) if cell.alignment else None,
        cell.number_format,
    )


def _apply_cell_snapshot(target_cell: Any, snapshot: _CellSnapshot) -> None:
    value, font, border, fill, alignment, number_format = snapshot
    assert_safe_cell_value(
        value, f"at cell {getattr(target_cell, 'coordinate', 'unknown')}"
    )
    target_cell.value = value
    if (
        font is None
        and border is None
        and fill is None
        and alignment is None
        and number_format is None
    ):
        _reset_cell_style(target_cell)
        return
    target_cell.font = font if font is not None else _DEFAULT_FONT
    target_cell.border = border if border is not None else _DEFAULT_BORDER
    target_cell.fill = fill if fill is not None else _DEFAULT_FILL
    target_cell.alignment = alignment if alignment is not None else _DEFAULT_ALIGNMENT
    target_cell.number_format = (
        number_format if number_format is not None else _DEFAULT_NUMBER_FORMAT
    )


def _clear_cell(cell: Any) -> None:
    cell.value = None
    _reset_cell_style(cell)


def _copy_cell_direct(source_cell: Any, target_cell: Any) -> None:
    assert_safe_cell_value(
        source_cell.value, f"at cell {getattr(target_cell, 'coordinate', 'unknown')}"
    )
    target_cell.value = source_cell.value
    if not source_cell.has_style:
        _reset_cell_style(target_cell)
        return
    target_cell.font = copy(source_cell.font) if source_cell.font else _DEFAULT_FONT
    target_cell.border = (
        copy(source_cell.border) if source_cell.border else _DEFAULT_BORDER
    )
    target_cell.fill = copy(source_cell.fill) if source_cell.fill else _DEFAULT_FILL
    target_cell.alignment = (
        copy(source_cell.alignment) if source_cell.alignment else _DEFAULT_ALIGNMENT
    )
    target_cell.number_format = (
        source_cell.number_format
        if source_cell.number_format is not None
        else _DEFAULT_NUMBER_FORMAT
    )


def _copy_coord(
    source_ws: Worksheet,
    target_ws: Worksheet,
    src_row: int,
    src_col: int,
    tgt_row: int,
    tgt_col: int,
) -> None:
    src_cell = source_ws._cells.get((src_row, src_col))
    if src_cell is None or (src_cell.value is None and not src_cell.has_style):
        tgt_cell = target_ws._cells.get((tgt_row, tgt_col))
        if tgt_cell is not None:
            _clear_cell(tgt_cell)
        return
    translated_val = translate_cell_formula(
        src_cell.value, src_row, src_col, tgt_row, tgt_col
    )
    assert_safe_cell_value(src_cell.value, f"copying from row {src_row}, col {src_col}")
    assert_safe_cell_value(translated_val, f"copying to row {tgt_row}, col {tgt_col}")
    target_cell = target_ws.cell(row=tgt_row, column=tgt_col)
    _copy_cell_direct(src_cell, target_cell)
    if translated_val is not src_cell.value:
        target_cell.value = translated_val


def copy_sheet(filename: str, source_sheet: str, target_sheet: str) -> dict[str, Any]:
    """Duplicate an existing worksheet within the same workbook."""
    validate_sheet_name(target_sheet)
    with workbook_session(filename, mode="edit") as wb:
        source = resolve_sheet(wb, source_sheet)
        if any(name.lower() == target_sheet.lower() for name in wb.sheetnames):
            raise SheetExistsError(f"Target sheet '{target_sheet}' already exists")
        target = wb.copy_worksheet(source)
        target.title = target_sheet
    return {
        "status": "success",
        "message": f"Sheet '{source_sheet}' copied to '{target_sheet}'",
    }


def delete_sheet(filename: str, sheet_name: str) -> dict[str, Any]:
    """Delete a worksheet while preventing removal of the sole remaining sheet."""
    with workbook_session(filename, mode="edit") as wb:
        sheet = resolve_sheet(wb, sheet_name)
        if len(wb.sheetnames) == 1:
            raise ValidationError("Cannot delete the only sheet in workbook")
        actual_name = sheet.title
        deleted_idx = wb.sheetnames.index(actual_name)
        owned_names = [
            dn.name
            for dn in sheet.defined_names.values()
            if not dn.name.casefold().startswith("_xlnm.")
        ]
        del wb[actual_name]
        removed_defined_names = sync_defined_names_on_delete(
            wb, actual_name, deleted_idx, owned_names
        )
    result: dict[str, Any] = {
        "status": "success",
        "message": f"Sheet '{sheet_name}' deleted",
    }
    if removed_defined_names:
        result["removed_defined_names"] = removed_defined_names
    return result


def rename_sheet(filename: str, old_name: str, new_name: str) -> dict[str, Any]:
    """Rename an existing worksheet."""
    validate_sheet_name(new_name)
    with workbook_session(filename, mode="edit") as wb:
        sheet = resolve_sheet(wb, old_name)
        if any(
            name.lower() == new_name.lower() and name != sheet.title
            for name in wb.sheetnames
        ):
            raise SheetExistsError(f"Sheet '{new_name}' already exists")
        actual_old_name = sheet.title
        sheet.title = new_name
        sync_defined_names_on_rename(wb, actual_old_name, new_name)
        rewrite_workbook_sheet_rename(wb, actual_old_name, new_name)
    return {
        "status": "success",
        "message": f"Sheet renamed from '{old_name}' to '{new_name}'",
    }


def copy_range(
    source_ws: Worksheet,
    target_ws: Worksheet,
    source_range: str,
    target_start: str | None = None,
) -> None:
    """Copy a cell range and its styles losslessly, including overlapping self-copies."""
    src_start_row, src_start_col, eff_end_row, eff_end_col = parse_bounded_range(
        source_range, MAX_RANGE_CELLS, RangeError, label="copying"
    )

    dest_ref = target_start if target_start is not None else source_range.split(":")[0]
    try:
        tgt_start_row, tgt_start_col, tgt_end_row, tgt_end_col = parse_cell_range(
            dest_ref
        )
    except ValueError as exc:
        raise ValidationError(f"Invalid target cell '{dest_ref}': {exc}") from exc
    if tgt_end_row is not None or tgt_end_col is not None:
        raise ValidationError(f"Target start must be a single cell, got '{dest_ref}'.")

    row_count = eff_end_row - src_start_row + 1
    col_count = eff_end_col - src_start_col + 1
    dest_end_row = tgt_start_row + row_count - 1
    dest_end_col = tgt_start_col + col_count - 1
    if dest_end_row > MAX_EXCEL_ROWS:
        raise RangeError(
            f"Destination range exceeds Excel row limit ({MAX_EXCEL_ROWS})."
        )
    if dest_end_col > MAX_EXCEL_COLS:
        raise RangeError(
            f"Destination range exceeds Excel column limit ({MAX_EXCEL_COLS})."
        )

    overlaps = (
        source_ws is target_ws
        and src_start_row <= dest_end_row
        and tgt_start_row <= eff_end_row
        and src_start_col <= dest_end_col
        and tgt_start_col <= eff_end_col
    )

    if not overlaps:
        for r_offset in range(row_count):
            src_row = src_start_row + r_offset
            tgt_row = tgt_start_row + r_offset
            for c_offset in range(col_count):
                _copy_coord(
                    source_ws,
                    target_ws,
                    src_row,
                    src_start_col + c_offset,
                    tgt_row,
                    tgt_start_col + c_offset,
                )
        return

    source_cells = source_ws._cells
    snapshots = [
        [
            _snapshot_cell(src_cell)
            if (src_cell := source_cells.get((row, col))) is not None
            else _EMPTY_SNAPSHOT
            for col in range(src_start_col, eff_end_col + 1)
        ]
        for row in range(src_start_row, eff_end_row + 1)
    ]

    target_cells = target_ws._cells
    for r_offset, row_snapshots in enumerate(snapshots):
        src_row = src_start_row + r_offset
        tgt_row = tgt_start_row + r_offset
        for c_offset, snapshot in enumerate(row_snapshots):
            src_col = src_start_col + c_offset
            tgt_col = tgt_start_col + c_offset
            if snapshot == _EMPTY_SNAPSHOT:
                tgt_cell = target_cells.get((tgt_row, tgt_col))
                if tgt_cell is not None:
                    _clear_cell(tgt_cell)
                continue
            translated_val = translate_cell_formula(
                snapshot[0], src_row, src_col, tgt_row, tgt_col
            )
            if translated_val is not snapshot[0]:
                snapshot = (translated_val, *snapshot[1:])
            target_cell = target_ws.cell(row=tgt_row, column=tgt_col)
            _apply_cell_snapshot(target_cell, snapshot)


def delete_range(
    worksheet: Worksheet, start_cell: str, end_cell: str | None = None
) -> None:
    """Clear cell values and reset formatting within a worksheet range."""
    start_row, start_col, eff_end_row, eff_end_col = parse_bounded_range(
        start_cell, MAX_RANGE_CELLS, RangeError, label="deletion", end_ref=end_cell
    )
    cells = worksheet._cells
    if not cells:
        return
    area = (eff_end_row - start_row + 1) * (eff_end_col - start_col + 1)
    if len(cells) < area:
        for (row, col), cell in cells.items():
            if start_row <= row <= eff_end_row and start_col <= col <= eff_end_col:
                _clear_cell(cell)
        return
    for row in range(start_row, eff_end_row + 1):
        for col in range(start_col, eff_end_col + 1):
            cell = cells.get((row, col))
            if cell is not None:
                _clear_cell(cell)


def merge_range(
    filename: str, sheet_name: str, start_cell: str, end_cell: str
) -> dict[str, Any]:
    """Merge a bounded rectangular range of cells."""
    start_row, start_col, end_row, end_col = parse_bounded_range(
        start_cell,
        MAX_MERGE_CELLS,
        RangeError,
        label="merging",
        end_ref=end_cell,
        require_range=True,
    )
    range_string = format_range_string(start_row, start_col, end_row, end_col)
    with workbook_session(filename, mode="edit") as wb:
        worksheet = resolve_sheet(wb, sheet_name)
        worksheet.merge_cells(range_string)
    return {
        "status": "success",
        "message": f"Range '{range_string}' merged in sheet '{sheet_name}'",
    }


def unmerge_range(
    filename: str, sheet_name: str, start_cell: str, end_cell: str
) -> dict[str, Any]:
    """Unmerge a previously merged cell range."""
    start_row, start_col, end_row, end_col = parse_bounded_range(
        start_cell,
        MAX_MERGE_CELLS,
        ValidationError,
        label="unmerging",
        end_ref=end_cell,
        require_range=True,
    )
    range_string = format_range_string(start_row, start_col, end_row, end_col)
    target_range = range_string.upper()
    with workbook_session(filename, mode="edit") as wb:
        worksheet = resolve_sheet(wb, sheet_name)
        merged_ranges = worksheet.merged_cells.ranges
        if not any(str(rng).upper() == target_range for rng in merged_ranges):
            raise RangeError(f"Range '{range_string}' is not merged")
        worksheet.unmerge_cells(range_string)
    return {
        "status": "success",
        "message": f"Range '{range_string}' unmerged successfully",
    }


def copy_range_operation(
    filename: str,
    sheet_name: str,
    source_start: str,
    source_end: str,
    target_start: str,
    target_sheet: str | None = None,
) -> dict[str, Any]:
    """Copy a cell range and styles within or across worksheets."""
    parse_bounded_range(
        source_start,
        MAX_RANGE_CELLS,
        RangeError,
        label="copying",
        end_ref=source_end,
        require_range=True,
    )
    with workbook_session(filename, mode="edit") as wb:
        source_ws = resolve_sheet(wb, sheet_name)
        target_ws = resolve_sheet(wb, target_sheet) if target_sheet else source_ws
        copy_range(source_ws, target_ws, f"{source_start}:{source_end}", target_start)
    return {"status": "success", "message": "Range copied successfully"}


def _shift_subrange(
    worksheet: Worksheet,
    start_row: int,
    start_col: int,
    eff_end_row: int,
    eff_end_col: int,
    max_row: int,
    max_col: int,
    shift_direction: str,
) -> None:
    _ = (max_row, max_col)
    cells_map: dict[tuple[int, int], Any] = worksheet._cells

    if shift_direction == "up":
        span = eff_end_row - start_row + 1
        affected_coords = [
            (r, c)
            for (r, c) in cells_map
            if start_col <= c <= eff_end_col and r >= start_row
        ]
        validate_cell_budget(
            len(affected_coords),
            MAX_SHIFT_CELLS,
            error_cls=RangeError,
            label="range shift",
        )
        shifted_snapshots: list[tuple[int, int, _CellSnapshot]] = []
        for r, c in affected_coords:
            if r > eff_end_row:
                cell = cells_map[(r, c)]
                if cell.value is not None or cell.has_style:
                    snapshot = _snapshot_cell(cell)
                    translated_val = translate_cell_formula(
                        snapshot[0], r, c, r - span, c
                    )
                    if translated_val is not snapshot[0]:
                        snapshot = (translated_val, *snapshot[1:])
                    shifted_snapshots.append((r - span, c, snapshot))
        for coord in affected_coords:
            del cells_map[coord]
        for target_row, target_col, snapshot in shifted_snapshots:
            _apply_cell_snapshot(
                worksheet.cell(row=target_row, column=target_col), snapshot
            )
        return

    span = eff_end_col - start_col + 1
    affected_coords = [
        (r, c)
        for (r, c) in cells_map
        if start_row <= r <= eff_end_row and c >= start_col
    ]
    validate_cell_budget(
        len(affected_coords),
        MAX_SHIFT_CELLS,
        error_cls=RangeError,
        label="range shift",
    )
    shifted_snapshots = []
    for r, c in affected_coords:
        if c > eff_end_col:
            cell = cells_map[(r, c)]
            if cell.value is not None or cell.has_style:
                snapshot = _snapshot_cell(cell)
                translated_val = translate_cell_formula(snapshot[0], r, c, r, c - span)
                if translated_val is not snapshot[0]:
                    snapshot = (translated_val, *snapshot[1:])
                shifted_snapshots.append((r, c - span, snapshot))
    for coord in affected_coords:
        del cells_map[coord]
    for target_row, target_col, snapshot in shifted_snapshots:
        _apply_cell_snapshot(
            worksheet.cell(row=target_row, column=target_col), snapshot
        )


def delete_range_operation(
    filename: str,
    sheet_name: str,
    start_cell: str,
    end_cell: str | None = None,
    shift_direction: str = "up",
) -> dict[str, Any]:
    """Delete a sub-range and shift only the affected column or row slice."""
    if shift_direction not in ("up", "left"):
        raise ValidationError(
            f"Invalid shift direction: {shift_direction}. Must be 'up' or 'left'"
        )
    start_row, start_col, eff_end_row, eff_end_col = parse_bounded_range(
        start_cell, MAX_RANGE_CELLS, RangeError, label="deletion", end_ref=end_cell
    )

    with workbook_session(filename, mode="edit") as wb:
        worksheet = resolve_sheet(wb, sheet_name)
        max_row = worksheet.max_row or 0
        max_col = worksheet.max_column or 0
        if eff_end_row > max_row:
            raise RangeError(f"End row {eff_end_row} out of bounds (1-{max_row})")
        if eff_end_col > max_col:
            raise RangeError(f"End column {eff_end_col} out of bounds (1-{max_col})")
        _shift_subrange(
            worksheet,
            start_row,
            start_col,
            eff_end_row,
            eff_end_col,
            max_row,
            max_col,
            shift_direction,
        )

    range_string = format_range_string(start_row, start_col, eff_end_row, eff_end_col)
    return {
        "status": "success",
        "message": f"Range {range_string} deleted successfully",
    }
