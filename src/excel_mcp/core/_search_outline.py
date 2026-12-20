"""Lightweight workbook outline extraction without full cell-grid loading."""

from __future__ import annotations

from typing import Any

from excel_mcp.core._io import resolve_sheet, workbook_session
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.models.response_models import SheetOutline, WorkbookOutline
from excel_mcp.utils.cell_utils import get_column_letter
from excel_mcp.utils.limits import MAX_OUTLINE_SHEETS

HEADER_SCAN_ROWS = 5


def _score_header_row(row: tuple[Any, ...]) -> tuple[list[tuple[int, str]], float]:
    """Score a candidate header row by non-empty count and non-formula text ratio."""
    entries: list[tuple[int, str]] = []
    text_count = 0
    numeric_count = 0

    for col_idx, val in enumerate(row, start=1):
        if val is None:
            continue
        text = str(val).strip()
        if not text:
            continue
        entries.append((col_idx, text))
        if isinstance(val, str):
            if not text.startswith("="):
                text_count += 1
        elif isinstance(val, int | float) and not isinstance(val, bool):
            numeric_count += 1

    non_empty = len(entries)
    if non_empty == 0:
        return [], 0.0

    text_ratio = text_count / non_empty
    numeric_ratio = numeric_count / non_empty
    score = non_empty * (1.0 + text_ratio - 0.5 * numeric_ratio)
    return entries, score


def _outline_single_sheet(ws: Any, name: str) -> tuple[SheetOutline, int]:
    max_r = ws.max_row or 0
    max_c = ws.max_column or 0
    dim = (
        getattr(ws, "dimensions", None)
        or f"A1:{get_column_letter(max(max_c, 1))}{max(max_r, 1)}"
    )

    headers: list[str] = []
    header_columns: dict[str, str] = {}
    header_row_idx = 1
    formula_count = 0
    has_formulas = False
    sheet_populated = 0
    sheet_warnings: list[str] = []

    if max_r > 0 and max_c > 0:
        header_scan_limit = min(max_r, 10)
        best_entries: list[tuple[int, str]] = []
        best_score = -1.0
        best_row = 1
        for r_idx, row in enumerate(
            ws.iter_rows(
                min_row=1,
                max_row=min(max_r, 500),
                max_col=min(max_c, 50),
                values_only=True,
            ),
            start=1,
        ):
            if r_idx <= header_scan_limit:
                row_entries, row_score = _score_header_row(row)
                if row_entries and row_score > best_score:
                    best_score = row_score
                    best_entries = row_entries
                    best_row = r_idx

            for val in row:
                if val is not None:
                    sheet_populated += 1
                    if isinstance(val, str) and val.startswith("="):
                        has_formulas = True
                        formula_count += 1

        headers = [text for _, text in best_entries]
        header_row_idx = best_row
        if best_entries:
            col_indices = [col_idx for col_idx, _ in best_entries]
            if col_indices != list(range(1, len(best_entries) + 1)):
                header_columns = {
                    get_column_letter(col_idx): text for col_idx, text in best_entries
                }

        if max_r > 500 or max_c > 50:
            sheet_warnings.append(
                f"Inspection capped at 500 rows and 50 cols (sheet dimensions: {max_r}x{max_c})"
            )

    return (
        SheetOutline(
            name=name,
            max_row=max_r,
            max_column=max_c,
            dimension=dim,
            headers=headers,
            header_row=header_row_idx,
            header_columns=header_columns,
            has_formulas=has_formulas,
            formula_count=formula_count,
            warnings=sheet_warnings,
        ),
        sheet_populated,
    )


def inspect_workbook_outline(
    filename: str,
    sheet_name: str | None = None,
    offset: int = 0,
    limit: int | None = None,
) -> WorkbookOutline:
    """Inspect structural outline of workbook without loading full cell grids into context."""
    if offset < 0:
        raise ValidationError("offset must be greater than or equal to 0.")
    if limit is not None and limit < 1:
        raise ValidationError("limit must be greater than or equal to 1.")
    if sheet_name == "":
        raise ValidationError("Sheet name cannot be empty.")

    sheet_outlines: list[SheetOutline] = []
    total_cells = 0
    workbook_warnings: list[str] = []
    total_sheets = 0
    truncated = False

    with workbook_session(
        filename, mode="read", data_only=False, streaming_read=True
    ) as wb:
        total_sheets = len(wb.sheetnames)
        if sheet_name is not None:
            ws = resolve_sheet(wb, sheet_name)
            outline, sheet_populated = _outline_single_sheet(ws, ws.title)
            total_cells += sheet_populated
            sheet_outlines.append(outline)
        else:
            available = wb.sheetnames[offset:]
            if limit is not None:
                selected_names = available[: min(limit, MAX_OUTLINE_SHEETS)]
                truncated = (offset + len(selected_names)) < total_sheets
            else:
                selected_names = available[:MAX_OUTLINE_SHEETS]
                if len(available) > MAX_OUTLINE_SHEETS:
                    truncated = True
                    workbook_warnings.append(
                        f"Workbook outline capped at {MAX_OUTLINE_SHEETS} of {total_sheets} sheets."
                    )
            for name in selected_names:
                outline, sheet_populated = _outline_single_sheet(wb[name], name)
                total_cells += sheet_populated
                sheet_outlines.append(outline)

    return WorkbookOutline(
        filename=filename,
        sheet_count=total_sheets,
        sheets=sheet_outlines,
        total_cells_populated=total_cells,
        warnings=workbook_warnings,
        truncated=truncated,
    )
