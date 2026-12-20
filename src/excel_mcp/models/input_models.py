"""Typed Pydantic input specifications for MCP tool parameters."""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field


class SheetChartStyleSpec(BaseModel):
    """Typed visual styling overrides for a chart inside SheetSpec."""

    model_config = ConfigDict(extra="forbid")

    show_legend: bool = Field(
        default=True,
        description="Whether to display the chart legend.",
    )
    legend_position: Literal["r", "l", "t", "b", "tr"] = Field(
        default="r",
        description="Legend placement ('r' right, 'l' left, 't' top, 'b' bottom, 'tr' top-right).",
    )
    show_data_labels: bool = Field(
        default=False,
        description="Whether to show numeric data value labels on series points.",
    )
    grid_lines: bool = Field(
        default=False,
        description="Whether to enable major gridlines on the chart axes.",
    )
    style_id: int | None = Field(
        default=None,
        description="Optional OOXML built-in chart style ID (1-48).",
    )
    scatter_style: str | None = Field(
        default=None,
        description="Optional scatter chart style (e.g. 'marker', 'lineMarker').",
    )


class SheetChartSpec(BaseModel):
    """Typed chart specification for embedding a chart in a built worksheet."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["bar", "line", "pie", "area", "scatter"] = Field(
        default="bar",
        description="Chart type to render ('bar', 'line', 'pie', 'area', or 'scatter').",
    )
    title: str = Field(
        default="Chart",
        description="Display title shown on the chart.",
    )
    position: str | None = Field(
        default=None,
        description="Optional anchor cell for the chart (defaults to column B below the table).",
    )
    data_column: int = Field(
        default=2,
        description="1-based column index containing the numeric data series.",
    )
    label_column: int = Field(
        default=1,
        description="1-based column index containing category labels.",
    )
    height: float = Field(
        default=12,
        description="Chart height in centimeters.",
    )
    width: float = Field(
        default=18,
        description="Chart width in centimeters.",
    )
    style_id: int | None = Field(
        default=None,
        description="Optional OOXML chart style ID (1-48).",
    )
    style: SheetChartStyleSpec | None = Field(
        default=None,
        description="Optional typed chart visual style overrides.",
    )
    x_axis: str | None = Field(
        default=None,
        description="Optional X-axis title.",
    )
    y_axis: str | None = Field(
        default=None,
        description="Optional Y-axis title.",
    )


class SheetDataValidationSpec(BaseModel):
    """Typed inline data validation rule specification for a built worksheet."""

    model_config = ConfigDict(extra="forbid")

    range: str | None = Field(
        default=None,
        description="Target cell range in A1 notation (e.g. 'A2:A100'). Alias for cell_range.",
    )
    cell_range: str | None = Field(
        default=None,
        description="Target cell range in A1 notation (e.g. 'A2:A100').",
    )
    type: (
        Literal["list", "whole", "decimal", "date", "time", "textLength", "custom"]
        | None
    ) = Field(
        default=None,
        description="Validation rule type (alias for validation_type; defaults to 'list').",
    )
    validation_type: (
        Literal["list", "whole", "decimal", "date", "time", "textLength", "custom"]
        | None
    ) = Field(
        default=None,
        description="Validation rule type: list, whole, decimal, date, time, textLength, or custom.",
    )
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
    ) = Field(
        default=None,
        description="Comparison operator for non-list validation rules.",
    )
    formula1: str | int | float | None = Field(
        default=None,
        description="List source (e.g. '\"Open,Closed\"'), lower bound, or custom formula.",
    )
    formula2: str | int | float | None = Field(
        default=None,
        description="Upper bound for between/notBetween validation rules.",
    )
    allow_blank: bool = Field(
        default=True,
        description="Whether empty cells are permitted by the validation rule.",
    )
    prompt_title: str | None = Field(
        default=None,
        description="Optional input-message title displayed when a cell is selected.",
    )
    prompt: str | None = Field(
        default=None,
        description="Optional input-message body displayed when a cell is selected.",
    )
    error_title: str | None = Field(
        default=None,
        description="Optional error-dialog title displayed on invalid input.",
    )
    error_message: str | None = Field(
        default=None,
        description="Optional error-dialog message displayed on invalid input.",
    )


class SheetSpec(BaseModel):
    """Typed specification for a single worksheet in a single-pass build."""

    model_config = ConfigDict(extra="forbid")

    name: str | None = Field(
        default=None,
        description="Worksheet tab name (defaults to 'SheetN' if omitted).",
    )
    title: str | None = Field(
        default=None,
        description="Optional merged title banner text placed in row 1.",
    )
    headers: list[Any] = Field(
        default_factory=list,
        description="Ordered list of column header labels.",
    )
    rows: list[list[Any]] = Field(
        default_factory=list,
        description="2D matrix of data rows (values or Excel formulas starting with '=').",
    )
    auto_totals: bool | list[str | int] | dict[str, str] = Field(
        default=False,
        description="True for SUM on all numeric columns, list of column names/0-based indices, or mapping of column name/index to aggregation function.",
    )
    currency_columns: list[str | int] = Field(
        default_factory=list,
        description="Column names or 0-based indices formatted as currency.",
    )
    numeric_columns: list[str | int] = Field(
        default_factory=list,
        description="Column names or 0-based indices formatted as numbers.",
    )
    chart: SheetChartSpec | None = Field(
        default=None,
        description="Optional single native chart configuration to embed on the worksheet.",
    )
    charts: list[SheetChartSpec] | SheetChartSpec | None = Field(
        default=None,
        description="Optional list of chart configurations (or single chart config) to embed on the worksheet.",
    )
    data_validations: list[SheetDataValidationSpec] | SheetDataValidationSpec | None = (
        Field(
            default=None,
            description="Optional list of inline data validation rules (or a single rule) to attach to the worksheet.",
        )
    )
    freeze_panes: str | None = Field(
        default=None,
        description="Optional cell coordinate to freeze panes (e.g. 'A2', 'A4').",
    )
    auto_filter: bool = Field(
        default=False,
        description="Whether to enable Excel AutoFilter on the table header row.",
    )
