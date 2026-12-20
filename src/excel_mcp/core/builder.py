"""Single-pass Excel workbook builder with presets, totals, validations, and charts."""

from __future__ import annotations

from collections.abc import Sequence
from copy import copy
from dataclasses import dataclass
import math
from typing import Any
import openpyxl
from pydantic import ValidationError as PydanticValidationError

from excel_mcp.core._builder_stream import (
    format_total_formula,
    record_col_width,
    stream_write_only_sheet,
)
from excel_mcp.core._io import validate_sheet_name, workbook_session
from excel_mcp.core.calculations import assert_safe_cell_value
from excel_mcp.core.chart import (
    SUPPORTED_CHART_TYPES,
    configure_ooxml_chart,
    populate_chart_series_from_columns,
)
from excel_mcp.core.data_validation import apply_data_validation_to_sheet
from excel_mcp.core.ooxml_formulas import serialize_cell_value_for_ooxml
from excel_mcp.core.presets import (
    CompiledWorkbookStyles,
    PresetStyleBundle,
    apply_column_widths,
    apply_header_style_bundle,
    compile_workbook_styles,
    get_preset,
    get_preset_style_bundle,
)
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.models.input_models import (
    SheetChartSpec,
    SheetDataValidationSpec,
    SheetSpec,
)
from excel_mcp.models.response_models import BuildWorkbookResult
from excel_mcp.utils.cell_utils import get_column_letter
from excel_mcp.utils.limits import (
    MAX_WORKBOOK_SHEETS,
    MAX_WRITE_CELLS,
    MAX_WRITE_ROWS,
    validate_cell_budget,
    validate_matrix_write_budget,
    validate_sheet_count,
)

__all__ = [
    "SUPPORTED_TOTAL_FUNCTIONS",
    "SheetChartSpec",
    "SheetDataValidationSpec",
    "SheetSpec",
    "build_single_pass_workbook",
]

SUPPORTED_TOTAL_FUNCTIONS = frozenset(
    {"SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "SUBTOTAL"}
)


def _render_chart(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    chart_config: SheetChartSpec | dict[str, Any],
    start_row: int,
    end_row: int,
    num_cols: int,
    *,
    chart_index: int = 0,
    has_headers: bool = True,
) -> None:
    cfg = (
        chart_config.model_dump(exclude_none=True)
        if isinstance(chart_config, SheetChartSpec)
        else chart_config
    )
    raw_type = cfg.get("type", "bar")
    ctype = str(raw_type).strip().lower()
    if ctype not in SUPPORTED_CHART_TYPES:
        supported = ", ".join(SUPPORTED_CHART_TYPES)
        raise ValueError(
            f"Unsupported chart type '{raw_type}'. Supported types: {supported}"
        )
    resolved_type = ctype
    title = cfg.get("title", "Chart")
    height = cfg.get("height", 12)
    width = cfg.get("width", 18)
    row_stride = max(math.ceil(float(height) * 2) + 2, 20)
    default_anchor = f"B{end_row + 3 + chart_index * row_stride}"
    chart_cell = cfg.get("position") or default_anchor

    data_col = cfg.get("data_column", 2)
    label_col = cfg.get("label_column", 1)

    for col_name, col_val in (("data_column", data_col), ("label_column", label_col)):
        if (
            isinstance(col_val, bool)
            or not isinstance(col_val, int)
            or col_val < 1
            or col_val > num_cols
        ):
            raise ValueError(
                f"chart {col_name} {col_val!r} out of bounds (1-{num_cols})"
            )

    raw_style = cfg.get("style")
    chart_style: dict[str, Any] | None = (
        dict(raw_style) if isinstance(raw_style, dict) else None
    )
    if "style_id" in cfg and cfg["style_id"] is not None:
        chart_style = dict(chart_style or {})
        chart_style.setdefault("style_id", cfg["style_id"])

    chart = configure_ooxml_chart(
        resolved_type,
        title=title,
        x_axis=cfg.get("x_axis"),
        y_axis=cfg.get("y_axis"),
        style=chart_style,
        default_style_id=10,
        width=width,
        height=height,
    )

    populate_chart_series_from_columns(
        chart,
        resolved_type,
        ws,
        start_row=start_row,
        end_row=end_row,
        category_col=label_col,
        value_cols=[data_col],
        has_headers=has_headers,
    )
    ws.add_chart(chart, chart_cell)


def _resolve_col_index(key: Any, headers: list[Any]) -> int | None:
    if isinstance(key, bool):
        return None
    if isinstance(key, int):
        return key if key >= 0 else None
    if headers and key in headers:
        return headers.index(key)
    if isinstance(key, str) and key.isdigit():
        return int(key)
    return None


def _resolve_col_indices(keys: Any, headers: list[Any]) -> set[int]:
    resolved: set[int] = set()
    for key in keys or ():
        idx = _resolve_col_index(key, headers)
        if idx is not None:
            resolved.add(idx)
    return resolved


def _is_numeric_value(val: Any) -> bool:
    return isinstance(val, int | float) and not isinstance(val, bool)


def _build_total_map(
    auto_totals: Any,
    headers: list[Any],
    num_cols: int,
    sheet_title: str,
    warnings: list[str] | None,
    rows: list[list[Any]] | None = None,
    currency_indices: set[int] | None = None,
    numeric_indices: set[int] | None = None,
) -> dict[int, str]:
    if isinstance(auto_totals, dict):
        items = list(auto_totals.items())
    elif isinstance(auto_totals, list):
        items = [(key, "SUM") for key in auto_totals]
    else:
        curr_set = currency_indices or set()
        num_set = numeric_indices or set()
        data_rows = rows or []
        target_cols = [
            col_idx
            for col_idx in range(1, num_cols)
            if (
                col_idx in curr_set
                or col_idx in num_set
                or any(
                    col_idx < len(row) and _is_numeric_value(row[col_idx])
                    for row in data_rows
                )
            )
        ]
        return dict.fromkeys(target_cols, "SUM")

    total_map: dict[int, str] = {}
    for key, raw_func in items:
        func_upper = str(raw_func).strip().upper()
        if func_upper not in SUPPORTED_TOTAL_FUNCTIONS:
            if warnings is not None:
                warnings.append(
                    f"Sheet '{sheet_title}' unsupported total function '{raw_func}', defaulting to SUM."
                )
            func_upper = "SUM"

        idx = _resolve_col_index(key, headers)
        if idx is None or idx == 0 or idx >= num_cols:
            if warnings is not None:
                warnings.append(
                    f"Sheet '{sheet_title}' could not apply auto_totals to column '{key}'."
                )
            continue
        total_map[idx] = func_upper
    return total_map


def _apply_sheet_data_validations(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    data_validations: Any,
    warnings: list[str] | None,
) -> None:
    specs = (
        [data_validations]
        if isinstance(data_validations, SheetDataValidationSpec | dict)
        else data_validations
    )
    for raw_dv in specs:
        if isinstance(raw_dv, SheetDataValidationSpec):
            dv_spec = raw_dv.model_dump(exclude_unset=True)
            dv_spec.setdefault("allow_blank", raw_dv.allow_blank)
        elif isinstance(raw_dv, dict):
            dv_spec = raw_dv
        else:
            if warnings is not None:
                warnings.append(
                    f"Sheet '{ws.title}' skipped invalid data_validation entry."
                )
            continue
        target_range = dv_spec.get("range") or dv_spec.get("cell_range")
        if not target_range:
            if warnings is not None:
                warnings.append(
                    f"Sheet '{ws.title}' skipped data validation missing range."
                )
            continue
        dv_type = str(dv_spec.get("type") or dv_spec.get("validation_type", "list"))
        raw_op = dv_spec.get("operator")
        if raw_op is not None:
            effective_op: str | None = str(raw_op)
        elif dv_type in {"list", "custom"} or "operator" in dv_spec:
            effective_op = None
        else:
            effective_op = "between"

        try:
            apply_data_validation_to_sheet(
                ws=ws,
                cell_range=str(target_range),
                validation_type=dv_type,
                operator=effective_op,
                allow_blank=bool(dv_spec.get("allow_blank", True)),
                **{
                    k: dv_spec.get(k)
                    for k in (
                        "formula1",
                        "formula2",
                        "prompt_title",
                        "prompt",
                        "error_title",
                        "error_message",
                    )
                },
            )
        except (ValidationError, ValueError, TypeError) as e:
            if warnings is not None:
                warnings.append(f"Sheet '{ws.title}' data validation warning: {e}")


@dataclass(frozen=True, slots=True)
class _SheetStyle:
    bundle: PresetStyleBundle
    compiled: CompiledWorkbookStyles


def _write_title_banner(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    title_banner: Any,
    num_cols: int,
    style: _SheetStyle,
    col_widths: dict[int, int] | None = None,
) -> int:
    if not title_banner:
        return 1
    assert_safe_cell_value(title_banner, f"in sheet '{ws.title}' title banner")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(num_cols, 1))
    banner_cell = ws.cell(row=1, column=1, value=title_banner)
    apply_header_style_bundle(banner_cell, style.bundle)
    banner_cell.font = style.bundle.banner_font
    ws.row_dimensions[1].height = 24
    return 3


def _write_headers(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    headers: list[Any],
    current_row: int,
    style: _SheetStyle,
    col_widths: dict[int, int] | None = None,
) -> int:
    if not headers:
        return current_row
    ws.row_dimensions[current_row].height = 22
    header_style = style.compiled.header
    for col_idx, header_text in enumerate(headers, start=1):
        assert_safe_cell_value(
            header_text, f"in sheet '{ws.title}' header col {col_idx}"
        )
        cell = ws.cell(row=current_row, column=col_idx, value=header_text)
        cell._style = copy(header_style)
        record_col_width(col_widths, col_idx, header_text)
    return current_row + 1


def _write_data_rows(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    rows: list[list[Any]],
    current_row: int,
    currency_indices: set[int],
    numeric_indices: set[int],
    style: _SheetStyle,
    col_widths: dict[int, int] | None = None,
) -> int:
    validate_matrix_write_budget(
        rows,
        start_row=current_row,
        start_col=1,
        max_rows=MAX_WRITE_ROWS,
        max_cells=MAX_WRITE_CELLS,
        error_cls=ValidationError,
        label=f"sheet '{ws.title}'",
    )
    compiled = style.compiled
    for r_idx, row_values in enumerate(rows, start=1):
        ws.row_dimensions[current_row].height = 20
        for col_idx, val in enumerate(row_values, start=1):
            assert_safe_cell_value(
                val, f"in sheet '{ws.title}' row {current_row} col {col_idx}"
            )
            cell = ws.cell(
                row=current_row,
                column=col_idx,
                value=serialize_cell_value_for_ooxml(val),
            )
            zero_idx = col_idx - 1
            is_curr = zero_idx in currency_indices
            is_num = (
                is_curr or (zero_idx in numeric_indices) or isinstance(val, int | float)
            )
            cell._style = copy(
                compiled.data_style(r_idx, is_numeric=is_num, is_currency=is_curr)
            )
            record_col_width(col_widths, col_idx, val)
        current_row += 1
    return current_row


def _write_auto_totals(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    auto_totals: Any,
    headers: list[Any],
    rows: list[list[Any]],
    num_cols: int,
    current_row: int,
    data_start_row: int,
    data_end_row: int,
    currency_indices: set[int],
    numeric_indices: set[int],
    style: _SheetStyle,
    warnings: list[str] | None,
    col_widths: dict[int, int] | None = None,
) -> int:
    if not auto_totals:
        return current_row
    compiled = style.compiled
    ws.row_dimensions[current_row].height = 22
    first_cell = ws.cell(row=current_row, column=1, value="Total")
    first_cell._style = copy(compiled.total_text)
    record_col_width(col_widths, 1, "Total")
    total_map = _build_total_map(
        auto_totals,
        headers,
        num_cols,
        ws.title,
        warnings,
        rows=rows,
        currency_indices=currency_indices,
        numeric_indices=numeric_indices,
    )
    for col_idx in range(2, num_cols + 1):
        cell = ws.cell(row=current_row, column=col_idx)
        zero_idx = col_idx - 1
        agg_func = total_map.get(zero_idx)
        val: Any = None
        if agg_func is not None:
            val = format_total_formula(agg_func, col_idx, data_start_row, data_end_row)
            cell.value = val
        cell._style = copy(
            compiled.total_style(
                is_numeric=agg_func is not None,
                is_currency=(zero_idx in currency_indices) and (agg_func is not None),
            )
        )
        record_col_width(col_widths, col_idx, val)
    return current_row + 1


def _render_sheet_charts(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    chart_config: Any,
    charts_config: list[Any],
    header_start_row: int,
    data_end_row: int,
    num_cols: int,
    warnings: list[str] | None,
    *,
    has_headers: bool = True,
) -> int:
    charts_rendered = 0
    all_charts = ([chart_config] if chart_config else []) + list(charts_config)
    for chart_index, chart_spec in enumerate(all_charts):
        try:
            _render_chart(
                ws=ws,
                chart_config=chart_spec,
                start_row=header_start_row,
                end_row=data_end_row,
                num_cols=num_cols,
                chart_index=chart_index,
                has_headers=has_headers,
            )
            charts_rendered += 1
        except Exception as e:
            if warnings is not None:
                warnings.append(f"Sheet '{ws.title}' chart generation warning: {e}")
    return charts_rendered


def _build_sheet_with_stats(
    ws: Any,
    spec: SheetSpec,
    style: _SheetStyle,
    auto_fit: bool = True,
    warnings: list[str] | None = None,
    *,
    write_only: bool = False,
) -> tuple[int, int]:
    headers, rows = spec.headers, spec.rows
    currency_indices = _resolve_col_indices(spec.currency_columns, headers)
    numeric_indices = _resolve_col_indices(spec.numeric_columns, headers)
    charts_config = (
        [spec.charts]
        if isinstance(spec.charts, SheetChartSpec | dict)
        else (spec.charts or [])
    )
    num_cols = len(headers) if headers else (len(rows[0]) if rows else 1)

    if write_only:
        total_map = (
            _build_total_map(
                spec.auto_totals,
                headers,
                num_cols,
                ws.title,
                warnings,
                rows=rows,
                currency_indices=currency_indices,
                numeric_indices=numeric_indices,
            )
            if rows and spec.auto_totals
            else None
        )
        header_start_row, data_end_row = stream_write_only_sheet(
            ws,
            headers=headers,
            rows=rows,
            compiled=style.compiled,
            currency_indices=currency_indices,
            numeric_indices=numeric_indices,
            num_cols=num_cols,
            total_map=total_map,
            freeze_panes=spec.freeze_panes,
            auto_filter=spec.auto_filter,
            auto_fit=auto_fit,
        )
    else:
        col_widths: dict[int, int] | None = {} if auto_fit else None
        header_start_row = _write_title_banner(
            ws, spec.title, num_cols, style, col_widths
        )
        data_start_row = _write_headers(
            ws, headers, header_start_row, style, col_widths
        )
        current_row = _write_data_rows(
            ws,
            rows,
            data_start_row,
            currency_indices,
            numeric_indices,
            style,
            col_widths,
        )
        data_end_row = current_row - 1
        if rows:
            _write_auto_totals(
                ws,
                spec.auto_totals,
                headers,
                rows,
                num_cols,
                current_row,
                data_start_row,
                data_end_row,
                currency_indices,
                numeric_indices,
                style,
                warnings,
                col_widths,
            )
        if spec.freeze_panes:
            ws.freeze_panes = spec.freeze_panes
        if spec.auto_filter and headers:
            filter_end_row = max(data_end_row, header_start_row)
            ws.auto_filter.ref = (
                f"A{header_start_row}:{get_column_letter(num_cols)}{filter_end_row}"
            )
        if spec.data_validations:
            _apply_sheet_data_validations(ws, spec.data_validations, warnings)
        if col_widths is not None:
            apply_column_widths(ws, col_widths)

    charts_rendered = (
        _render_sheet_charts(
            ws,
            spec.chart,
            charts_config,
            header_start_row,
            data_end_row,
            num_cols,
            warnings,
            has_headers=bool(headers),
        )
        if rows
        else 0
    )
    return len(rows), charts_rendered


def _can_use_write_only(validated_specs: list[tuple[str, SheetSpec]]) -> bool:
    return bool(validated_specs) and all(
        not spec.title and not spec.data_validations for _, spec in validated_specs
    )


def build_single_pass_workbook(
    filename: str,
    sheets: Sequence[SheetSpec | dict[str, Any]],
    preset: str = "corporate",
    auto_fit: bool = True,
    font_name: str | None = None,
    font_size: float | None = None,
) -> BuildWorkbookResult:
    """Construct an entire Excel workbook in one atomic pass."""
    validate_sheet_count(
        len(sheets),
        max_sheets=MAX_WORKBOOK_SHEETS,
        error_cls=ValidationError,
        label="workbook build",
    )
    resolved_preset = get_preset(preset)
    normalized_preset = str(resolved_preset["name"])
    validated_specs: list[tuple[str, SheetSpec]] = []
    seen_names: set[str] = set()
    total_workbook_rows = 0
    total_workbook_cells = 0
    for i, s_data in enumerate(sheets):
        try:
            spec = SheetSpec.model_validate(s_data)
        except PydanticValidationError as exc:
            raise ValidationError(f"Invalid sheet specification: {exc}") from exc
        sheet_name = spec.name if spec.name is not None else f"Sheet{i + 1}"
        validate_sheet_name(sheet_name)
        lowered = sheet_name.lower()
        if lowered in seen_names:
            raise ValidationError(
                f"Duplicate sheet name '{sheet_name}' in workbook specification"
            )
        seen_names.add(lowered)

        header_start_row = 3 if spec.title else 1
        data_start_row = header_start_row + (1 if spec.headers else 0)
        extra_rows = 1 if (spec.rows and spec.auto_totals) else 0
        row_count, _max_row_len, row_cells = validate_matrix_write_budget(
            spec.rows,
            start_row=data_start_row,
            start_col=1,
            max_rows=MAX_WRITE_ROWS,
            max_cells=MAX_WRITE_CELLS,
            extra_rows=extra_rows,
            min_cols=len(spec.headers),
            error_cls=ValidationError,
            label=f"sheet '{sheet_name}'",
        )
        sheet_cells = row_cells + len(spec.headers) + (1 if spec.title else 0)
        validate_cell_budget(
            sheet_cells,
            MAX_WRITE_CELLS,
            error_cls=ValidationError,
            label=f"sheet '{sheet_name}'",
        )
        total_workbook_rows += row_count
        if total_workbook_rows > MAX_WRITE_ROWS:
            raise ValidationError(
                f"Row count ({total_workbook_rows}) exceeds maximum allowed for workbook build ({MAX_WRITE_ROWS})."
            )
        total_workbook_cells += sheet_cells
        validate_cell_budget(
            total_workbook_cells,
            MAX_WRITE_CELLS,
            error_cls=ValidationError,
            label="workbook build",
        )
        validated_specs.append((sheet_name, spec))

    sheets_created: list[str] = []
    total_rows = 0
    charts_count = 0
    warnings: list[str] = []
    use_write_only = _can_use_write_only(validated_specs)
    bundle = get_preset_style_bundle(preset, font_name, font_size)

    with workbook_session(
        filename, mode="create", initial_sheet=None, write_only=use_write_only
    ) as wb:
        default_sheet = wb.active
        sheet_style: _SheetStyle | None = None

        for i, (sheet_name, spec) in enumerate(validated_specs):
            if i == 0 and default_sheet is not None:
                ws = default_sheet
                ws.title = sheet_name
            else:
                ws = wb.create_sheet(title=sheet_name)

            if sheet_style is None:
                sheet_style = _SheetStyle(
                    bundle=bundle,
                    compiled=compile_workbook_styles(ws, bundle),
                )

            sheets_created.append(sheet_name)
            rows_inserted, charts_rendered = _build_sheet_with_stats(
                ws=ws,
                spec=spec,
                style=sheet_style,
                auto_fit=auto_fit,
                warnings=warnings,
                write_only=use_write_only,
            )
            total_rows += rows_inserted
            charts_count += charts_rendered

    return BuildWorkbookResult(
        filename=filename,
        sheets_created=sheets_created,
        total_rows_inserted=total_rows,
        preset_applied=normalized_preset,
        charts_created=charts_count,
        warnings=warnings,
        message=f"Successfully built workbook with {len(sheets_created)} sheets and {total_rows} rows.",
    )
