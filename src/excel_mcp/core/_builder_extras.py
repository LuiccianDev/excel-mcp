"""Chart rendering and inline data validation helpers for single-pass builds."""

from __future__ import annotations

import math
from typing import Any

import openpyxl

from excel_mcp.core.chart import (
    SUPPORTED_CHART_TYPES,
    configure_ooxml_chart,
    populate_chart_series_from_columns,
)
from excel_mcp.core.data_validation import apply_data_validation_to_sheet
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.models.input_models import SheetChartSpec, SheetDataValidationSpec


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
