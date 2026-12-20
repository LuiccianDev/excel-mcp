"""Chart and pivot table tools for Excel MCP Server."""

from __future__ import annotations

from typing import Any

from excel_mcp.core.chart import (
    ChartStyleSpec,
    ChartType,
    create_chart_in_sheet as create_chart_impl,
)
from excel_mcp.core.pivot import (
    AggFunc,
    create_pivot_table as create_pivot_table_impl,
)
from excel_mcp.utils.guards import tool_guard


@tool_guard(path_param="filename")
def create_chart(
    filename: str,
    sheet_name: str,
    data_range: str,
    chart_type: ChartType,
    target_cell: str,
    title: str = "",
    x_axis: str = "",
    y_axis: str = "",
    style: ChartStyleSpec | None = None,
) -> dict[str, Any]:
    """Create a chart in a worksheet based on a specified data range.

    Args:
        filename (str): The path to the Excel workbook.
        sheet_name (str): The name of the worksheet where the chart will be created.
        data_range (str): The cell range containing the data for the chart (e.g., "A1:B10").
        chart_type (ChartType): The type of chart to create ('bar', 'line', 'pie', 'scatter', 'area').
        target_cell (str): The top-left cell where the chart will be anchored.
        title (str, optional): The title of the chart. Defaults to "".
        x_axis (str, optional): The label for the x-axis. Defaults to "".
        y_axis (str, optional): The label for the y-axis. Defaults to "".
        style (ChartStyleSpec | None, optional): Typed chart styling overrides (`show_legend`, `legend_position`, `show_data_labels`, `grid_lines`). Defaults to None.

    Returns:
        dict[str, Any]: A status dictionary indicating success or failure, with a descriptive message.
    """
    extra_kwargs: dict[str, Any] = {"style": style} if style is not None else {}
    return create_chart_impl(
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


@tool_guard(path_param="filename")
def create_pivot_table(
    filename: str,
    sheet_name: str,
    data_range: str,
    rows: list[str],
    values: list[str],
    columns: list[str] | None = None,
    agg_func: AggFunc = "sum",
) -> dict[str, Any]:
    """Create a dynamic formula-backed summary table in a new worksheet.

    Generates a structured Excel ``Table`` on a dedicated ``<sheet>_pivot``
    worksheet populated with live Excel aggregation formulas (``SUMIFS``,
    ``COUNTIFS``, ``AVERAGEIFS``, ``_xlfn.MINIFS``, ``_xlfn.MAXIFS``)
    referencing the source worksheet range. This tool produces a dynamic
    formula-backed summary table rather than a native OOXML PivotCache.

    Args:
        filename (str): The path to the Excel workbook.
        sheet_name (str): The name of the source worksheet containing the data.
        data_range (str): The source data range (e.g., "A1:D100", "$A$1:$D$100", or "Sales!$A$1:$D$100").
        rows (list[str]): Column headers from the data range to group by as rows.
        values (list[str]): Column headers to aggregate in the summary table.
        columns (list[str] | None, optional): Optional column headers to cross-tabulate as columns. Defaults to None.
        agg_func (AggFunc, optional): Aggregation function to apply ('sum', 'average', 'count', 'min', 'max'). Defaults to "sum".

    Returns:
        dict[str, Any]: A status dictionary with summary table metadata, including ``summary_type="dynamic_formula_table"`` and ``native_pivot_cache=False``.
    """
    return create_pivot_table_impl(
        filename=filename,
        sheet_name=sheet_name,
        data_range=data_range,
        rows=rows,
        values=values,
        columns=columns or [],
        agg_func=agg_func,
    )
