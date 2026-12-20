"""Native Excel chart creation with cross-sheet and quoted-sheet support."""

from __future__ import annotations

from collections.abc import Sequence
from typing import Any, Final, Literal, cast

from openpyxl.chart import (
    AreaChart,
    BarChart,
    LineChart,
    PieChart,
    Reference,
    ScatterChart,
    Series,
)
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.legend import Legend
from openpyxl.chart.marker import Marker
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict, Field

from excel_mcp.core._io import atomic_save, workbook_session
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.utils.cell_utils import parse_cell_range, validate_cell_reference
from excel_mcp.utils.limits import MAX_CHART_SERIES, validate_chart_series_count

ChartType = Literal["line", "bar", "pie", "scatter", "area"]

_CHART_CLASSES: Final[dict[str, type[Any]]] = {
    "line": LineChart,
    "bar": BarChart,
    "pie": PieChart,
    "scatter": ScatterChart,
    "area": AreaChart,
}
SUPPORTED_CHART_TYPES: Final[frozenset[str]] = frozenset(_CHART_CLASSES)
VALID_SCATTER_STYLES: Final[frozenset[str]] = frozenset(
    {"line", "lineMarker", "marker", "smooth", "smoothMarker"}
)
MIN_CHART_STYLE_ID: Final[int] = 1
MAX_CHART_STYLE_ID: Final[int] = 48

_SUPPORTED_STYLE_KEYS: Final[frozenset[str]] = frozenset(
    {"show_legend", "legend_position", "show_data_labels", "grid_lines"}
)


def _unquote_sheet_name(raw_sheet: str) -> str:
    stripped = raw_sheet.strip()
    if len(stripped) >= 2 and stripped.startswith("'") and stripped.endswith("'"):
        return stripped[1:-1].replace("''", "'")
    return stripped


def _non_empty_title(value: str | None) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text if text else None


def _validate_style_id(style_id: Any) -> int:
    if (
        isinstance(style_id, bool)
        or not isinstance(style_id, int)
        or not (MIN_CHART_STYLE_ID <= style_id <= MAX_CHART_STYLE_ID)
    ):
        raise ValueError(
            f"Invalid chart style_id {style_id!r}: "
            f"must be an integer between {MIN_CHART_STYLE_ID} and {MAX_CHART_STYLE_ID}"
        )
    return int(style_id)


def validate_chart_range(
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
    *,
    require_headers: bool = True,
) -> None:
    """Validate that a chart data range has enough rows and columns."""
    min_rows = 2 if require_headers else 1
    num_rows = end_row - start_row + 1
    num_cols = end_col - start_col + 1
    if num_rows < min_rows or num_cols < 2:
        raise ValueError(
            f"Chart data range must contain at least {min_rows} row(s) and 2 columns "
            f"(got {num_rows} row(s) x {num_cols} column(s))"
        )


def _parse_chart_data_range(
    wb: Any, default_ws: Worksheet, data_range: str
) -> tuple[Worksheet, int, int, int, int]:
    if "!" in data_range:
        raw_sheet, cell_range = data_range.rsplit("!", 1)
        range_sheet_name = _unquote_sheet_name(raw_sheet)
        if range_sheet_name not in wb.sheetnames:
            raise LookupError(
                f"Sheet '{range_sheet_name}' referenced in data range not found"
            )
        data_ws = cast(Worksheet, wb[range_sheet_name])
    else:
        data_ws = default_ws
        cell_range = data_range

    start_row, start_col, end_row, end_col = parse_cell_range(
        cell_range.replace("$", "")
    )
    if end_row is None or end_col is None:
        raise ValueError("Data range must specify both start and end cells")
    return data_ws, start_row, start_col, end_row, end_col


def _configure_cartesian_axes(chart: Any) -> None:
    if hasattr(chart, "x_axis") and chart.x_axis is not None:
        chart.x_axis.axPos = "b"
        chart.x_axis.delete = False
        chart.x_axis.tickLblPos = "nextTo"
    if hasattr(chart, "y_axis") and chart.y_axis is not None:
        chart.y_axis.axPos = "l"
        chart.y_axis.delete = False
        chart.y_axis.tickLblPos = "nextTo"


def _apply_chart_style(
    chart: Any,
    style: dict[str, Any] | None,
    *,
    default_style_id: int | None = None,
) -> None:
    style_id = style.get("style_id") if style else None
    if style_id is not None:
        chart.style = _validate_style_id(style_id)
    elif default_style_id is not None:
        chart.style = _validate_style_id(default_style_id)

    if not style:
        return
    supported_keys = _SUPPORTED_STYLE_KEYS | {"style_id", "scatter_style"}
    unknown_keys = sorted(str(k) for k in (set(style.keys()) - supported_keys))
    if unknown_keys:
        supported = ", ".join(sorted(supported_keys))
        raise ValueError(
            f"Unsupported chart style option(s): {', '.join(unknown_keys)}. "
            f"Supported options: {supported}"
        )
    if style.get("show_legend", True):
        chart.legend = Legend()
        chart.legend.position = style.get("legend_position", "r")
    else:
        chart.legend = None
    if style.get("show_data_labels", False):
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showVal = True
    if style.get("grid_lines", False):
        if hasattr(chart, "x_axis") and chart.x_axis is not None:
            chart.x_axis.majorGridlines = ChartLines()
        if hasattr(chart, "y_axis") and chart.y_axis is not None:
            chart.y_axis.majorGridlines = ChartLines()


def configure_ooxml_chart(
    chart_type: str,
    *,
    title: str | None = None,
    x_axis: str | None = None,
    y_axis: str | None = None,
    style: dict[str, Any] | None = None,
    default_style_id: int | None = None,
    width: float | None = None,
    height: float | None = None,
) -> Any:
    """Instantiate and configure an OOXML-compliant openpyxl chart."""
    chart_type_lower = chart_type.lower()
    chart_class = _CHART_CLASSES.get(chart_type_lower)
    if not chart_class:
        raise ValueError(
            f"Unsupported chart type: {chart_type}. "
            f"Supported types: {', '.join(_CHART_CLASSES.keys())}"
        )

    chart = chart_class()
    if isinstance(chart, ScatterChart):
        scatter_style = style.get("scatter_style", "marker") if style else "marker"
        if (
            not isinstance(scatter_style, str)
            or scatter_style not in VALID_SCATTER_STYLES
        ):
            raise ValueError(
                f"Invalid scatter_style {scatter_style!r}. "
                f"Supported styles: {', '.join(sorted(VALID_SCATTER_STYLES))}"
            )
        chart.scatterStyle = scatter_style

    _configure_cartesian_axes(chart)

    clean_title = _non_empty_title(title)
    if clean_title is not None:
        chart.title = clean_title
    clean_x_axis = _non_empty_title(x_axis)
    if (
        clean_x_axis is not None
        and hasattr(chart, "x_axis")
        and chart.x_axis is not None
    ):
        chart.x_axis.title = clean_x_axis
    clean_y_axis = _non_empty_title(y_axis)
    if (
        clean_y_axis is not None
        and hasattr(chart, "y_axis")
        and chart.y_axis is not None
    ):
        chart.y_axis.title = clean_y_axis

    _apply_chart_style(chart, style, default_style_id=default_style_id)

    if width is not None:
        chart.width = width
    if height is not None:
        chart.height = height
    return chart


def populate_chart_series_from_columns(
    chart: Any,
    chart_type: str,
    data_ws: Worksheet,
    *,
    start_row: int,
    end_row: int,
    category_col: int,
    value_cols: Sequence[int],
    has_headers: bool = True,
) -> None:
    """Populate chart series and category/X references from worksheet columns."""
    if not value_cols:
        raise ValueError("Chart requires at least one value column")
    min_rows = 2 if has_headers else 1
    if end_row - start_row + 1 < min_rows:
        raise ValueError(f"Chart data range must contain at least {min_rows} row(s)")

    chart_type_lower = chart_type.lower()
    data_first_row = start_row + 1 if has_headers else start_row

    if chart_type_lower == "scatter":
        validate_chart_series_count(
            len(value_cols),
            max_series=MAX_CHART_SERIES,
            error_cls=ValidationError,
            chart_type="scatter",
        )
        for col in value_cols:
            x_values = Reference(
                data_ws, min_row=data_first_row, max_row=end_row, min_col=category_col
            )
            y_values = Reference(
                data_ws, min_row=start_row, max_row=end_row, min_col=col
            )
            series = Series(y_values, x_values, title_from_data=has_headers)
            series.marker = Marker(symbol="circle")
            chart.series.append(series)
        return

    data = Reference(
        data_ws,
        min_row=start_row,
        max_row=end_row,
        min_col=value_cols[0],
        max_col=value_cols[-1],
    )
    cats = Reference(
        data_ws, min_row=data_first_row, max_row=end_row, min_col=category_col
    )
    chart.add_data(data, titles_from_data=has_headers)
    chart.set_categories(cats)


def _populate_chart_series(
    chart: Any,
    chart_type_lower: str,
    data_ws: Worksheet,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
) -> None:
    validate_chart_range(start_row, start_col, end_row, end_col, require_headers=True)
    populate_chart_series_from_columns(
        chart,
        chart_type_lower,
        data_ws,
        start_row=start_row,
        end_row=end_row,
        category_col=start_col,
        value_cols=range(start_col + 1, end_col + 1),
        has_headers=True,
    )


_VALID_LEGEND_POSITIONS: Final[tuple[str, ...]] = ("r", "l", "t", "b", "tr")


def _validate_legend_position(style: dict[str, Any] | None) -> None:
    if not style or "legend_position" not in style:
        return
    legend_position = style["legend_position"]
    if (
        not isinstance(legend_position, str)
        or legend_position not in _VALID_LEGEND_POSITIONS
    ):
        raise ValueError(
            f"Invalid legend_position '{legend_position}'. "
            f"Allowed values: {', '.join(_VALID_LEGEND_POSITIONS)}"
        )


class ChartStyleSpec(BaseModel):
    """Typed visual styling overrides for a worksheet chart."""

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


def create_chart_in_sheet(
    filename: str,
    sheet_name: str,
    data_range: str,
    chart_type: str,
    target_cell: str,
    title: str = "",
    x_axis: str = "",
    y_axis: str = "",
    style: ChartStyleSpec | dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Create a chart on ``sheet_name`` referencing ``data_range``."""
    try:
        chart_type_lower = chart_type.lower()
        if chart_type_lower not in _CHART_CLASSES:
            return {
                "status": "error",
                "message": (
                    f"Unsupported chart type: {chart_type}. "
                    f"Supported types: {', '.join(_CHART_CLASSES.keys())}"
                ),
            }

        style_dict: dict[str, Any] | None = (
            style.model_dump(exclude_none=True)
            if isinstance(style, ChartStyleSpec)
            else style
        )

        if not validate_cell_reference(target_cell):
            return {
                "status": "error",
                "message": (
                    f"Invalid target cell '{target_cell}': "
                    "expected a valid Excel cell reference (e.g., 'D2')"
                ),
            }

        try:
            _validate_legend_position(style_dict)
        except ValueError as exc:
            return {"status": "error", "message": str(exc)}

        with workbook_session(filename, mode="edit", save=False) as wb:
            if sheet_name not in wb.sheetnames:
                return {"status": "error", "message": f"Sheet '{sheet_name}' not found"}
            target_ws = cast(Worksheet, wb[sheet_name])

            try:
                data_ws, start_row, start_col, end_row, end_col = (
                    _parse_chart_data_range(wb, target_ws, data_range)
                )
                validate_chart_range(
                    start_row, start_col, end_row, end_col, require_headers=True
                )
            except LookupError as exc:
                return {"status": "error", "message": str(exc)}
            except ValueError as exc:
                return {
                    "status": "error",
                    "message": f"Invalid data range format: {exc}",
                }

            try:
                chart = configure_ooxml_chart(
                    chart_type_lower,
                    title=title,
                    x_axis=x_axis,
                    y_axis=y_axis,
                    style=style_dict,
                    width=15,
                    height=7.5,
                )
            except ValueError as exc:
                return {"status": "error", "message": str(exc)}

            try:
                _populate_chart_series(
                    chart,
                    chart_type_lower,
                    data_ws,
                    start_row,
                    start_col,
                    end_row,
                    end_col,
                )
            except ValidationError as exc:
                return {"status": "error", "message": str(exc)}

            try:
                target_ws.add_chart(chart, target_cell)
            except ValueError as exc:
                return {"status": "error", "message": f"Invalid target cell: {exc}"}

            atomic_save(wb, filename)

        return {
            "status": "success",
            "message": f"{chart_type.capitalize()} chart created successfully",
            "details": {
                "type": chart_type,
                "location": target_cell,
                "data_range": data_range,
            },
        }
    except Exception as exc:
        return {
            "status": "error",
            "message": f"Unexpected error creating chart: {exc}",
        }
