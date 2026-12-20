"""Design presets and visual styling definitions for Excel spreadsheets.

Provides professional visual design presets (corporate, financial, modern, compact)
with standardized typography, header fills, zebra-striping, accounting borders,
and automatic column width calculation.
"""

from __future__ import annotations

from copy import copy
from dataclasses import dataclass
from functools import lru_cache
from typing import Any, Literal

from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.exceptions.exception_core import ValidationError

PresetName = Literal["corporate", "financial", "modern", "compact"]


# -----------------------------------------------------------------------------
# Color Palettes & Preset Definitions
# -----------------------------------------------------------------------------

PRESETS: dict[str, dict[str, Any]] = {
    "corporate": {
        "name": "corporate",
        "font_name": "Calibri",
        "header_font_size": 11,
        "data_font_size": 11,
        "header_fill": "1F4E79",  # Deep Navy Blue
        "header_font_color": "FFFFFF",  # Pure White
        "zebra_fill": "EDF2F8",  # Soft Ice Blue
        "border_color": "D9D9D9",  # Light Gray
        "total_fill": "D9E1F2",  # Highlighted Soft Blue
        "number_format": "#,##0.00",
        "currency_format": "$#,##0.00",
        "date_format": "YYYY-MM-DD",
    },
    "financial": {
        "name": "financial",
        "font_name": "Calibri",
        "header_font_size": 11,
        "data_font_size": 11,
        "header_fill": "1E4620",  # Forest Green
        "header_font_color": "FFFFFF",  # Pure White
        "zebra_fill": "F0F6F1",  # Pale Mint Tint
        "border_color": "BFBFBF",  # Medium Gray
        "total_fill": "E2EFDA",  # Soft Green Accent
        "number_format": "#,##0.00",
        "currency_format": "$#,##0.00",
        "date_format": "YYYY-MM-DD",
    },
    "modern": {
        "name": "modern",
        "font_name": "Segoe UI",
        "header_font_size": 10.5,
        "data_font_size": 10.5,
        "header_fill": "2F3542",  # Charcoal / Slate
        "header_font_color": "FFFFFF",  # Pure White
        "zebra_fill": "F8F9FA",  # Off-white / Cool Gray
        "border_color": "E0E0E0",  # Minimalist Soft Gray
        "total_fill": "E9ECEF",  # Cool Gray Highlight
        "number_format": "#,##0.00",
        "currency_format": "$#,##0.00",
        "date_format": "YYYY-MM-DD",
    },
    "compact": {
        "name": "compact",
        "font_name": "Arial",
        "header_font_size": 9.5,
        "data_font_size": 9.5,
        "header_fill": "4A6572",  # Steel Gray
        "header_font_color": "FFFFFF",  # Pure White
        "zebra_fill": "F5F5F5",  # Very Light Gray
        "border_color": "CCCCCC",  # Standard Border
        "total_fill": "E0E0E0",  # Distinct Total Fill
        "number_format": "#,##0.00",
        "currency_format": "$#,##0.00",
        "date_format": "YYYY-MM-DD",
    },
}


@dataclass(frozen=True, slots=True)
class PresetStyleBundle:
    """Immutable collection of shared openpyxl styles for a preset configuration."""

    header_font: Font
    banner_font: Font
    header_fill: PatternFill
    header_alignment: Alignment
    thin_border: Border
    data_font: Font
    zebra_fill: PatternFill
    plain_fill: PatternFill
    total_font: Font
    total_fill: PatternFill
    total_border: Border
    left_alignment: Alignment
    right_alignment: Alignment
    number_format: str
    currency_format: str
    date_format: str


def get_preset(preset_name: str | None) -> dict[str, Any]:
    """Retrieve preset dictionary by name, defaulting to 'corporate' when None."""
    if preset_name is None:
        return PRESETS["corporate"]
    key = preset_name.lower().strip()
    if key not in PRESETS:
        valid_presets = ", ".join(PRESETS.keys())
        raise ValidationError(
            f"Unknown preset '{preset_name}'. Valid presets: {valid_presets}"
        )
    return PRESETS[key]


@lru_cache(maxsize=64)
def _build_preset_style_bundle(
    preset_key: str,
    font_name: str | None,
    font_size: float | None,
) -> PresetStyleBundle:
    preset = PRESETS.get(preset_key, PRESETS["corporate"])
    effective_font_name = font_name or preset["font_name"]
    header_size = font_size if font_size is not None else preset["header_font_size"]
    data_size = font_size if font_size is not None else preset["data_font_size"]

    thin = Side(border_style="thin", color=preset["border_color"])
    double = Side(border_style="double", color="000000")

    return PresetStyleBundle(
        header_font=Font(
            name=effective_font_name,
            size=header_size,
            bold=True,
            color=preset["header_font_color"],
        ),
        banner_font=Font(
            name=effective_font_name,
            size=min(header_size + 1, 12),
            bold=True,
            color=preset["header_font_color"],
        ),
        header_fill=PatternFill(
            start_color=preset["header_fill"],
            end_color=preset["header_fill"],
            fill_type="solid",
        ),
        header_alignment=Alignment(
            horizontal="center", vertical="center", wrap_text=True
        ),
        thin_border=Border(left=thin, right=thin, top=thin, bottom=thin),
        data_font=Font(
            name=effective_font_name,
            size=data_size,
            bold=False,
            color="000000",
        ),
        zebra_fill=PatternFill(
            start_color=preset["zebra_fill"],
            end_color=preset["zebra_fill"],
            fill_type="solid",
        ),
        plain_fill=PatternFill(fill_type=None),
        total_font=Font(
            name=effective_font_name,
            size=data_size,
            bold=True,
            color="000000",
        ),
        total_fill=PatternFill(
            start_color=preset["total_fill"],
            end_color=preset["total_fill"],
            fill_type="solid",
        ),
        total_border=Border(left=thin, right=thin, top=thin, bottom=double),
        left_alignment=Alignment(horizontal="left", vertical="center"),
        right_alignment=Alignment(horizontal="right", vertical="center"),
        number_format=preset["number_format"],
        currency_format=preset["currency_format"],
        date_format=preset["date_format"],
    )


def get_preset_style_bundle(
    preset_name: str | None = None,
    font_name: str | None = None,
    font_size: float | None = None,
) -> PresetStyleBundle:
    """Return a cached immutable style bundle for the given preset and font overrides."""
    key = (preset_name or "corporate").lower().strip()
    resolved_key = key if key in PRESETS else "corporate"
    return _build_preset_style_bundle(resolved_key, font_name, font_size)


def apply_header_style_bundle(cell: Any, bundle: PresetStyleBundle) -> None:
    """Apply cached header styling to a cell without per-cell allocations."""
    cell.font = bundle.header_font
    cell.fill = bundle.header_fill
    cell.alignment = bundle.header_alignment
    cell.border = bundle.thin_border


def apply_data_cell_style_bundle(
    cell: Any,
    bundle: PresetStyleBundle,
    row_idx: int,
    *,
    is_total: bool = False,
    is_numeric: bool = False,
    is_currency: bool = False,
) -> None:
    """Apply cached data or total cell styling without per-cell allocations."""
    if is_total:
        cell.font = bundle.total_font
        cell.fill = bundle.total_fill
        cell.border = bundle.total_border
    else:
        cell.font = bundle.data_font
        cell.fill = bundle.zebra_fill if row_idx % 2 == 0 else bundle.plain_fill
        cell.border = bundle.thin_border

    if is_numeric or is_currency:
        cell.alignment = bundle.right_alignment
        cell.number_format = (
            bundle.currency_format if is_currency else bundle.number_format
        )
    else:
        cell.alignment = bundle.left_alignment


@dataclass(frozen=True, slots=True)
class CompiledWorkbookStyles:
    """Pre-registered openpyxl StyleArray indices for O(1) per-cell style assignment."""

    header: Any
    banner: Any
    odd_text: Any
    odd_numeric: Any
    odd_currency: Any
    even_text: Any
    even_numeric: Any
    even_currency: Any
    total_text: Any
    total_numeric: Any
    total_currency: Any

    def data_style(self, row_idx: int, *, is_numeric: bool, is_currency: bool) -> Any:
        if row_idx % 2 == 0:
            if is_currency:
                return self.even_currency
            return self.even_numeric if is_numeric else self.even_text
        if is_currency:
            return self.odd_currency
        return self.odd_numeric if is_numeric else self.odd_text

    def total_style(self, *, is_numeric: bool, is_currency: bool) -> Any:
        if is_currency:
            return self.total_currency
        return self.total_numeric if is_numeric else self.total_text


def compile_workbook_styles(
    ws: Any, bundle: PresetStyleBundle
) -> CompiledWorkbookStyles:
    """Register all preset style variants once on ws's workbook and return StyleArrays."""

    def _compile_header() -> Any:
        cell = WriteOnlyCell(ws)
        apply_header_style_bundle(cell, bundle)
        return copy(cell._style)

    def _compile_banner() -> Any:
        cell = WriteOnlyCell(ws)
        apply_header_style_bundle(cell, bundle)
        cell.font = bundle.banner_font
        return copy(cell._style)

    def _compile_data(
        row_idx: int, *, is_total: bool, is_numeric: bool, is_currency: bool
    ) -> Any:
        cell = WriteOnlyCell(ws)
        apply_data_cell_style_bundle(
            cell,
            bundle,
            row_idx=row_idx,
            is_total=is_total,
            is_numeric=is_numeric,
            is_currency=is_currency,
        )
        return copy(cell._style)

    return CompiledWorkbookStyles(
        header=_compile_header(),
        banner=_compile_banner(),
        odd_text=_compile_data(1, is_total=False, is_numeric=False, is_currency=False),
        odd_numeric=_compile_data(
            1, is_total=False, is_numeric=True, is_currency=False
        ),
        odd_currency=_compile_data(
            1, is_total=False, is_numeric=True, is_currency=True
        ),
        even_text=_compile_data(2, is_total=False, is_numeric=False, is_currency=False),
        even_numeric=_compile_data(
            2, is_total=False, is_numeric=True, is_currency=False
        ),
        even_currency=_compile_data(
            2, is_total=False, is_numeric=True, is_currency=True
        ),
        total_text=_compile_data(1, is_total=True, is_numeric=False, is_currency=False),
        total_numeric=_compile_data(
            1, is_total=True, is_numeric=True, is_currency=False
        ),
        total_currency=_compile_data(
            1, is_total=True, is_numeric=True, is_currency=True
        ),
    )


def apply_header_style(
    cell: Any,
    preset_name: str | None = None,
    font_name: str | None = None,
    font_size: float | None = None,
) -> None:
    """Apply standard high-contrast header formatting to a cell."""
    bundle = get_preset_style_bundle(preset_name, font_name, font_size)
    apply_header_style_bundle(cell, bundle)


def apply_data_cell_style(
    cell: Any,
    row_idx: int,
    preset_name: str | None = None,
    is_total: bool = False,
    is_numeric: bool = False,
    is_currency: bool = False,
    font_name: str | None = None,
    font_size: float | None = None,
) -> None:
    """Apply data cell typography, fill (with zebra striping), and borders."""
    bundle = get_preset_style_bundle(preset_name, font_name, font_size)
    apply_data_cell_style_bundle(
        cell,
        bundle,
        row_idx,
        is_total=is_total,
        is_numeric=is_numeric,
        is_currency=is_currency,
    )


def measure_cell_text_width(val: Any) -> int:
    """Measure display width of a cell value using auto-fit formula and newline rules."""
    if val is None:
        return 0
    sval = str(val)
    if sval.startswith("="):
        return 10  # len("123,456.78")
    if "\n" not in sval:
        return len(sval)
    return max(len(line) for line in sval.split("\n"))


def apply_column_widths(
    ws: Any,
    col_max_lengths: dict[int, int],
    min_width: int = 12,
    max_width: int = 50,
) -> None:
    """Write computed column widths to worksheet column_dimensions."""
    for col_idx, max_len in col_max_lengths.items():
        col_letter = get_column_letter(col_idx)
        adjusted_width = max(max_len + 4, min_width)
        ws.column_dimensions[col_letter].width = min(adjusted_width, max_width)


def auto_fit_column_widths(
    ws: Worksheet, min_width: int = 12, max_width: int = 50
) -> None:
    """Automatically adjust column widths based on maximum cell content length."""
    multi_col_merges = [
        (rng.min_row, rng.max_row, rng.min_col, rng.max_col)
        for rng in ws.merged_cells.ranges
        if rng.max_col > rng.min_col
    ]
    col_max_lengths: dict[int, int] = {}
    for col_idx, col in enumerate(ws.columns, start=1):
        max_len = 0
        for cell in col:
            # Skip MergedCell objects and cells inside multi-column merged ranges
            if type(cell).__name__ == "MergedCell":
                continue
            if (
                multi_col_merges
                and cell.row is not None
                and cell.column is not None
                and any(
                    min_r <= cell.row <= max_r and min_c <= cell.column <= max_c
                    for min_r, max_r, min_c, max_c in multi_col_merges
                )
            ):
                continue
            line_len = measure_cell_text_width(cell.value)
            if line_len > max_len:
                max_len = line_len
        col_max_lengths[col_idx] = max_len

    apply_column_widths(ws, col_max_lengths, min_width=min_width, max_width=max_width)
