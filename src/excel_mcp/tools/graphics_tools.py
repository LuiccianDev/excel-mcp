"""Chart and pivot table tools for Excel MCP Server."""

from __future__ import annotations

from typing import Any

from excel_mcp.core.chart import create_chart_in_sheet as create_chart_impl
from excel_mcp.core.pivot import create_pivot_table as create_pivot_table_impl
from excel_mcp.models.response_models import (
    ChartResult,
    PivotTableResult,
    ToolErrorDetail,
    ToolResponse,
)
from excel_mcp.utils.guards import tool_guard


@tool_guard(path_param="filename")
def create_chart(
    filename: str,
    sheet_name: str,
    data_range: str,
    chart_type: str,
    target_cell: str,
    title: str = "",
    x_axis: str = "",
    y_axis: str = "",
    style: dict[str, Any] | None = None,
) -> ToolResponse[ChartResult]:
    """Create a chart in a worksheet based on a specified data range.

    Args:
        filename (str): The path to the Excel workbook.
        sheet_name (str): The name of the worksheet where the chart will be created.
        data_range (str): The cell range containing the data for the chart (e.g., "A1:B10").
        chart_type (str): The type of chart to create (e.g., 'bar', 'line', 'pie', 'scatter').
        target_cell (str): The top-left cell where the chart will be anchored.
        title (str, optional): The title of the chart. Defaults to "".
        x_axis (str, optional): The label for the x-axis. Defaults to "".
        y_axis (str, optional): The label for the y-axis. Defaults to "".
        style (dict[str, Any] | None, optional): Optional styling overrides (`show_legend`, `show_data_labels`, `grid_lines`, `style_id`, etc.). Defaults to None.

    Returns:
        ToolResponse[ChartResult]: Typed response with chart details inside `data`.
    """
    extra_kwargs: dict[str, Any] = {"style": style} if style is not None else {}
    res = create_chart_impl(
        filename=filename,
        sheet_name=sheet_name,
        data_range=data_range,
        chart_type=chart_type,
        target_cell=target_cell,
        title=title,
        x_axis=x_axis,
        y_axis=y_axis,
        **extra_kwargs,
    )
    if res.get("status") != "success":
        return ToolResponse(
            status="error",
            message=str(res.get("message", "Failed to create chart")),
            error=ToolErrorDetail(
                error_type="ChartError",
                operation="create_chart",
                filename=filename,
            ),
        )
    return ToolResponse(
        status="success",
        data=ChartResult.model_validate(res["details"]),
        message=res.get("message"),
    )


@tool_guard(path_param="filename")
def create_pivot_table(
    filename: str,
    sheet_name: str,
    data_range: str,
    rows: list[str],
    values: list[str],
    columns: list[str] | None = None,
    agg_func: str = "sum",
) -> ToolResponse[PivotTableResult]:
    """Create a pivot table in a worksheet to summarize and analyze data from a given range.

    Args:
        filename (str): The path to the Excel workbook.
        sheet_name (str): The name of the worksheet where the pivot table will be created.
        data_range (str): The source data range for the pivot table (e.g., "A1:D100").
        rows (list[str]): A list of column headers from the data range to use as rows in the pivot table.
        values (list[str]): A list of column headers to use for aggregation in the pivot table.
        columns (list[str] | None, optional): A list of column headers to use as columns. Defaults to None.
        agg_func (str, optional): The aggregation function to apply to the values ('sum', 'average', 'count', 'min', 'max'). Defaults to "sum".

    Returns:
        ToolResponse[PivotTableResult]: Typed response with pivot table details inside `data`.
    """
    res = create_pivot_table_impl(
        filename=filename,
        sheet_name=sheet_name,
        data_range=data_range,
        rows=rows,
        values=values,
        columns=columns or [],
        agg_func=agg_func,
    )
    if res.get("status") != "success":
        err_msg = str(
            res.get("error") or res.get("message") or "Failed to create pivot table"
        )
        return ToolResponse(
            status="error",
            message=err_msg,
            error=ToolErrorDetail(
                error_type="PivotError",
                operation="create_pivot_table",
                filename=filename,
            ),
        )
    return ToolResponse(
        status="success",
        data=PivotTableResult.model_validate(res["details"]),
        message=res.get("message"),
    )
