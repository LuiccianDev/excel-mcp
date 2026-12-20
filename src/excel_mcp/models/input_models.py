"""Typed Pydantic input specifications for MCP tool parameters."""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field


class SheetChartStyleSpec(BaseModel):
    """Typed visual styling overrides for a chart inside SheetSpec."""

    model_config = ConfigDict(extra="forbid")

    show_legend: bool = Field(default=True, description="Show chart legend.")
    legend_position: Literal["r", "l", "t", "b", "tr"] = Field(
        default="r", description="Legend side (r/l/t/b/tr)."
    )
    show_data_labels: bool = Field(
        default=False, description="Show series value labels."
    )
    grid_lines: bool = Field(default=False, description="Enable major gridlines.")
    style_id: int | None = Field(default=None, description="OOXML style ID (1-48).")
    scatter_style: str | None = Field(
        default=None, description="Scatter style (e.g. 'marker', 'lineMarker')."
    )


class SheetChartSpec(BaseModel):
    """Typed chart specification for embedding a chart in a built worksheet."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["bar", "line", "pie", "area", "scatter"] = Field(
        default="bar", description="Chart type."
    )
    title: str = Field(default="Chart", description="Chart title.")
    position: str | None = Field(
        default=None, description="Anchor cell (default: below table)."
    )
    data_column: int = Field(default=2, description="1-based data column index.")
    label_column: int = Field(default=1, description="1-based label column index.")
    height: float = Field(default=12, description="Height in cm.")
    width: float = Field(default=18, description="Width in cm.")
    style_id: int | None = Field(default=None, description="OOXML style ID (1-48).")
    style: SheetChartStyleSpec | None = Field(
        default=None, description="Visual style overrides."
    )
    x_axis: str | None = Field(default=None, description="X-axis title.")
    y_axis: str | None = Field(default=None, description="Y-axis title.")


class SheetDataValidationSpec(BaseModel):
    """Typed inline data validation rule specification for a built worksheet."""

    model_config = ConfigDict(extra="forbid")

    range: str | None = Field(
        default=None, description="A1 range (e.g. 'A2:A100'); alias for cell_range."
    )
    cell_range: str | None = Field(default=None, description="A1 target range.")
    type: (
        Literal["list", "whole", "decimal", "date", "time", "textLength", "custom"]
        | None
    ) = Field(default=None, description="Rule type alias (default 'list').")
    validation_type: (
        Literal["list", "whole", "decimal", "date", "time", "textLength", "custom"]
        | None
    ) = Field(default=None, description="Rule type.")
    operator: (
        Literal[
            "between",
            "notBetween",
            "equal",
            "notEqual",
            "greaterThan",
            "lessThan",
            "greaterThanOrEqual",
            "lessThanOrEqual",
        ]
        | None
    ) = Field(default=None, description="Comparison operator.")
    formula1: str | int | float | None = Field(
        default=None, description="List (e.g. '\"Open,Closed\"'), min, or formula."
    )
    formula2: str | int | float | None = Field(
        default=None, description="Upper bound for between/notBetween."
    )
    allow_blank: bool = Field(default=True, description="Allow empty cells.")
    prompt_title: str | None = Field(default=None, description="Input prompt title.")
    prompt: str | None = Field(default=None, description="Input prompt message.")
    error_title: str | None = Field(default=None, description="Error dialog title.")
    error_message: str | None = Field(default=None, description="Error dialog message.")


class SheetSpec(BaseModel):
    """Typed specification for a single worksheet in a single-pass build."""

    model_config = ConfigDict(extra="forbid")

    name: str | None = Field(default=None, description="Tab name (default 'SheetN').")
    title: str | None = Field(default=None, description="Merged banner text in row 1.")
    headers: list[Any] = Field(
        default_factory=list, description="Column header labels."
    )
    rows: list[list[Any]] = Field(
        default_factory=list, description="2D data rows (values or '=' formulas)."
    )
    auto_totals: bool | list[str | int] | dict[str, str] = Field(
        default=False,
        description="True for SUM on numeric cols, col list, or {col: agg_func} map.",
    )
    currency_columns: list[str | int] = Field(
        default_factory=list, description="Currency column names or 0-based indices."
    )
    numeric_columns: list[str | int] = Field(
        default_factory=list, description="Numeric column names or 0-based indices."
    )
    chart: SheetChartSpec | None = Field(
        default=None, description="Single chart config."
    )
    charts: list[SheetChartSpec] | SheetChartSpec | None = Field(
        default=None, description="List of chart configs (or single chart)."
    )
    data_validations: list[SheetDataValidationSpec] | SheetDataValidationSpec | None = (
        Field(default=None, description="Inline data validation rule(s).")
    )
    freeze_panes: str | None = Field(
        default=None, description="Freeze panes cell (e.g. 'A2', 'A4')."
    )
    auto_filter: bool = Field(default=False, description="Enable table AutoFilter.")
