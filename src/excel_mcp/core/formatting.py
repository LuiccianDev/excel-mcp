from copy import copy
import re
from typing import Any, Final, Literal, TypedDict

from openpyxl.formatting.rule import (
    CellIsRule,
    ColorScaleRule,
    DataBarRule,
    FormulaRule,
    IconSetRule,
)
from openpyxl.styles import (
    Alignment,
    Border,
    Color,
    Font,
    PatternFill,
    Protection,
    Side,
)
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict, Field

from excel_mcp.core._io import atomic_save, workbook_session
from excel_mcp.utils.cell_utils import (
    assert_range_cell_limit,
    parse_cell_range,
    validate_cell_reference,
)
from excel_mcp.utils.validation_utils import validate_formula_secure

MAX_FORMAT_CELLS: Final[int] = 100_000

BorderStyle = Literal[
    "dashDot",
    "dashDotDot",
    "dashed",
    "dotted",
    "double",
    "hair",
    "medium",
    "mediumDashDot",
    "mediumDashDotDot",
    "mediumDashed",
    "slantDashDot",
    "thick",
    "thin",
    "none",
    None,
]

UnderlineStyle = Literal[
    "single", "double", "singleAccounting", "doubleAccounting", "none"
]

HorizontalAlignment = Literal["left", "center", "right"]


class FontArgs(TypedDict, total=False):
    bold: bool
    italic: bool
    underline: UnderlineStyle | None
    size: int
    color: Color


class CellProtectionSpec(BaseModel):
    """Typed cell protection settings applied to a formatted range."""

    model_config = ConfigDict(extra="forbid")

    locked: bool = Field(
        default=True,
        description="Whether the cell is locked when worksheet protection is enabled.",
    )
    hidden: bool = Field(
        default=False,
        description="Whether the cell formula is hidden when worksheet protection is enabled.",
    )


class ConditionalFormatFillSpec(BaseModel):
    """Typed solid fill specification for conditional formatting rules."""

    model_config = ConfigDict(extra="forbid")

    fgColor: str = Field(
        default="FFC7CE",
        description="Fill foreground color as 6-digit RRGGBB or 8-digit AARRGGBB hex string (e.g. 'FFC7CE').",
    )


class ConditionalFormatParamsSpec(BaseModel):
    """Typed parameters forwarded to openpyxl conditional formatting rule builders."""

    model_config = ConfigDict(extra="forbid")

    operator: str | None = Field(
        default=None,
        description="Comparison operator for 'cell_is' rules (e.g. 'greaterThan', 'lessThan', 'between', 'equal').",
    )
    formula: list[str] | str | None = Field(
        default=None,
        description="Formula expression or list of expressions for 'cell_is' or 'formula' rules.",
    )
    stopIfTrue: bool | None = Field(
        default=None,
        description="Whether to stop evaluating subsequent rules if this rule matches.",
    )
    fill: ConditionalFormatFillSpec | None = Field(
        default=None,
        description="Optional solid fill color applied when 'cell_is' or 'formula' matches.",
    )
    start_type: str | None = Field(
        default=None,
        description="Threshold type for 'color_scale' or 'data_bar' start point (e.g. 'min', 'num', 'percent').",
    )
    start_value: str | int | float | None = Field(
        default=None,
        description="Start threshold value for 'color_scale' or 'data_bar' rules.",
    )
    start_color: str | None = Field(
        default=None,
        description="Start hex color for 'color_scale' rules.",
    )
    mid_type: str | None = Field(
        default=None,
        description="Threshold type for 3-color 'color_scale' midpoint.",
    )
    mid_value: str | int | float | None = Field(
        default=None,
        description="Midpoint threshold value for 3-color 'color_scale' rules.",
    )
    mid_color: str | None = Field(
        default=None,
        description="Midpoint hex color for 3-color 'color_scale' rules.",
    )
    end_type: str | None = Field(
        default=None,
        description="Threshold type for 'color_scale' or 'data_bar' end point (e.g. 'max', 'num', 'percent').",
    )
    end_value: str | int | float | None = Field(
        default=None,
        description="End threshold value for 'color_scale' or 'data_bar' rules.",
    )
    end_color: str | None = Field(
        default=None,
        description="End hex color for 'color_scale' rules.",
    )
    color: str | None = Field(
        default=None,
        description="Bar hex color for 'data_bar' rules.",
    )
    showValue: bool | None = Field(
        default=None,
        description="Whether to display cell values alongside 'data_bar' or 'icon_set' visuals.",
    )
    minLength: int | None = Field(
        default=None,
        description="Minimum bar length percentage for 'data_bar' rules.",
    )
    maxLength: int | None = Field(
        default=None,
        description="Maximum bar length percentage for 'data_bar' rules.",
    )
    icon_style: str | None = Field(
        default=None,
        description="Icon set style name for 'icon_set' rules (e.g. '3TrafficLights1', '3Arrows').",
    )
    type: str | None = Field(
        default=None,
        description="Threshold type for 'icon_set' rules (e.g. 'percent', 'num', 'percentile').",
    )
    values: list[str | int | float] | None = Field(
        default=None,
        description="Threshold values list for 'icon_set' rules.",
    )
    percent: bool | None = Field(
        default=None,
        description="Whether 'icon_set' thresholds are interpreted as percentages.",
    )
    reverse: bool | None = Field(
        default=None,
        description="Whether to reverse the icon order for 'icon_set' rules.",
    )


class ConditionalFormatSpec(BaseModel):
    """Typed conditional formatting rule specification."""

    model_config = ConfigDict(extra="forbid")

    type: Literal["color_scale", "data_bar", "icon_set", "formula", "cell_is"] = Field(
        description="Conditional formatting rule type.",
    )
    params: ConditionalFormatParamsSpec = Field(
        default_factory=ConditionalFormatParamsSpec,
        description="Rule-specific parameters for the selected conditional formatting type.",
    )


_CONDITIONAL_RULE_BUILDERS: Final[dict[str, Any]] = {
    "color_scale": ColorScaleRule,
    "data_bar": DataBarRule,
    "icon_set": IconSetRule,
    "formula": FormulaRule,
    "cell_is": CellIsRule,
}


_HEX_COLOR_RE: Final[re.Pattern[str]] = re.compile(r"^[0-9A-F]{6}([0-9A-F]{2})?$")
_CF_FORMULA_SCALAR_KEYS: Final[tuple[str, ...]] = (
    "start_value",
    "mid_value",
    "end_value",
    "min_value",
    "max_value",
)


def _normalize_argb(color: str) -> str:
    if not isinstance(color, str):
        raise ValueError(f"Invalid hex color {color!r}: expected hex string.")
    cleaned = color.strip().lstrip("#").upper()
    if not _HEX_COLOR_RE.fullmatch(cleaned):
        raise ValueError(
            f"Invalid hex color '{color}': expected 6-digit RRGGBB or 8-digit AARRGGBB."
        )
    return f"FF{cleaned}" if len(cleaned) == 6 else cleaned


def _validate_conditional_format_formulas(
    rule_type: str, params: dict[str, Any]
) -> str | None:
    candidates: list[str] = []
    formula_val = params.get("formula")
    if isinstance(formula_val, str):
        if formula_val:
            candidates.append(formula_val)
    elif isinstance(formula_val, list | tuple):
        candidates.extend(item for item in formula_val if isinstance(item, str))

    if rule_type == "formula" and not any(item.strip() for item in candidates):
        return (
            "Conditional format formula rule requires a non-empty 'formula' parameter."
        )

    for key in _CF_FORMULA_SCALAR_KEYS:
        val = params.get(key)
        if isinstance(val, str) and val != "":
            candidates.append(val)

    values_val = params.get("values")
    if isinstance(values_val, list | tuple):
        candidates.extend(
            item for item in values_val if isinstance(item, str) and item != ""
        )

    for expr in candidates:
        ok, msg = validate_formula_secure(expr)
        if not ok:
            return f"Conditional format formula security validation failed: {msg}"
    return None


_CF_BORDER_SIDE_KEYS: Final[frozenset[str]] = frozenset(
    {
        "left",
        "right",
        "top",
        "bottom",
        "diagonal",
        "vertical",
        "horizontal",
        "start",
        "end",
    }
)


def _build_font(
    bold: bool,
    italic: bool,
    underline: bool,
    font_size: int | None,
    font_color: str | None,
) -> FontArgs:
    font_args: FontArgs = {}
    if bold:
        font_args["bold"] = True
    if italic:
        font_args["italic"] = True
    if underline:
        font_args["underline"] = "single"
    if font_size is not None:
        font_args["size"] = font_size
    if font_color is not None:
        font_args["color"] = Color(rgb=_normalize_argb(font_color))
    return font_args


def _build_cf_fill(fill_spec: dict[str, Any]) -> PatternFill:
    raw_fg = fill_spec.get("fgColor")
    if raw_fg is None:
        raw_fg = fill_spec.get("start_color")
    if raw_fg is None:
        raw_fg = fill_spec.get("color")
    fill_color = _normalize_argb(raw_fg if raw_fg is not None else "FFC7CE")
    fill_type = fill_spec.get("fill_type") or "solid"
    return PatternFill(
        start_color=fill_color,
        end_color=fill_color,
        fill_type=fill_type,
    )


def _build_cf_font(font_spec: dict[str, Any]) -> Font:
    font_kwargs = dict(font_spec)
    raw_color = font_kwargs.get("color")
    if isinstance(raw_color, str):
        font_kwargs["color"] = Color(rgb=_normalize_argb(raw_color))
    raw_underline = font_kwargs.get("underline")
    if isinstance(raw_underline, bool):
        font_kwargs["underline"] = "single" if raw_underline else None
    return Font(**font_kwargs)


def _build_cf_side(side_spec: Any) -> Side:
    if isinstance(side_spec, Side):
        return side_spec
    if isinstance(side_spec, str):
        return Side(style=None if side_spec == "none" else side_spec)
    if isinstance(side_spec, dict):
        side_kwargs = dict(side_spec)
        raw_color = side_kwargs.get("color")
        if isinstance(raw_color, str):
            side_kwargs["color"] = Color(rgb=_normalize_argb(raw_color))
        return Side(**side_kwargs)
    raise ValueError(f"Invalid conditional format border side: {side_spec!r}")


def _build_cf_border(border_spec: dict[str, Any]) -> Border:
    if not any(key in border_spec for key in _CF_BORDER_SIDE_KEYS) and (
        "style" in border_spec or "border_style" in border_spec
    ):
        side = _build_cf_side(border_spec)
        return Border(left=side, right=side, top=side, bottom=side)
    border_kwargs: dict[str, Any] = {}
    for key, val in border_spec.items():
        if key in _CF_BORDER_SIDE_KEYS and val is not None:
            border_kwargs[key] = _build_cf_side(val)
        else:
            border_kwargs[key] = val
    return Border(**border_kwargs)


def _build_fill(bg_color: str | None) -> PatternFill | None:
    if bg_color is None:
        return None
    normalized = _normalize_argb(bg_color)
    return PatternFill(
        start_color=Color(rgb=normalized),
        end_color=Color(rgb=normalized),
        fill_type="solid",
    )


def _build_border(border_style: BorderStyle, border_color: str | None) -> Border | None:
    if border_style is None or border_style == "none":
        return None
    side = Side(
        style=border_style,
        color=Color(rgb=_normalize_argb(border_color or "000000")),
    )
    return Border(left=side, right=side, top=side, bottom=side)


def _apply_conditional_formatting(
    sheet: Worksheet, range_str: str, conditional_format: dict[str, Any]
) -> dict[str, Any] | None:
    rule_type = conditional_format.get("type")
    if not rule_type:
        return {
            "status": "error",
            "message": "Conditional format type not specified",
        }
    builder = _CONDITIONAL_RULE_BUILDERS.get(rule_type)
    if builder is None:
        return {
            "status": "error",
            "message": f"Invalid conditional format type: {rule_type}",
        }
    params = dict(conditional_format.get("params", {}))
    formula_err = _validate_conditional_format_formulas(rule_type, params)
    if formula_err is not None:
        return {"status": "error", "message": formula_err}
    if "formula" in params:
        raw_formula = params["formula"]
        if isinstance(raw_formula, str):
            params["formula"] = [raw_formula.lstrip().lstrip("=")]
        elif isinstance(raw_formula, list | tuple):
            params["formula"] = [
                item.lstrip().lstrip("=") if isinstance(item, str) else item
                for item in raw_formula
            ]
    try:
        if rule_type in ("cell_is", "formula"):
            if isinstance(params.get("fill"), dict):
                params["fill"] = _build_cf_fill(params["fill"])
            if isinstance(params.get("font"), dict):
                params["font"] = _build_cf_font(params["font"])
            if isinstance(params.get("border"), dict):
                params["border"] = _build_cf_border(params["border"])
        sheet.conditional_formatting.add(range_str, builder(**params))
    except Exception as e:
        return {
            "status": "error",
            "message": f"Failed to apply conditional formatting: {str(e)}",
        }
    return None


def format_range(
    filename: str,
    sheet_name: str,
    start_cell: str,
    end_cell: str | None = None,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    font_size: int | None = None,
    font_color: str | None = None,
    bg_color: str | None = None,
    border_style: BorderStyle = None,
    border_color: str | None = None,
    number_format: str | None = None,
    alignment: HorizontalAlignment | None = None,
    wrap_text: bool = False,
    merge_cells: bool = False,
    protection: CellProtectionSpec | dict[str, Any] | None = None,
    conditional_format: ConditionalFormatSpec | dict[str, Any] | None = None,
) -> dict[str, Any]:
    if not validate_cell_reference(start_cell):
        return {
            "status": "error",
            "message": f"Invalid start cell reference: {start_cell}",
        }
    if end_cell and not validate_cell_reference(end_cell):
        return {"status": "error", "message": f"Invalid end cell reference: {end_cell}"}
    try:
        with workbook_session(
            filename, mode="upsert", initial_sheet=None, save=False
        ) as wb:
            if sheet_name not in wb.sheetnames:
                return {"status": "error", "message": f"Sheet '{sheet_name}' not found"}
            sheet = wb[sheet_name]
            try:
                start_row, start_col, end_row, end_col = parse_cell_range(
                    start_cell, end_cell
                )
            except ValueError as e:
                return {"status": "error", "message": f"Invalid cell range: {str(e)}"}
            eff_end_row = end_row if end_row is not None else start_row
            eff_end_col = end_col if end_col is not None else start_col
            try:
                assert_range_cell_limit(
                    start_row,
                    start_col,
                    eff_end_row,
                    eff_end_col,
                    MAX_FORMAT_CELLS,
                    ValueError,
                    label="formatting",
                )
            except ValueError as e:
                return {"status": "error", "message": str(e)}

            font_updates = _build_font(bold, italic, underline, font_size, font_color)
            fill = _build_fill(bg_color)
            border = _build_border(border_style, border_color)
            align = (
                Alignment(horizontal=alignment, vertical="center", wrap_text=wrap_text)
                if alignment is not None or wrap_text
                else None
            )
            protection_dict = (
                protection.model_dump()
                if isinstance(protection, CellProtectionSpec)
                else protection
            )
            protect = Protection(**protection_dict) if protection_dict else None

            for row in range(start_row, eff_end_row + 1):
                for col in range(start_col, eff_end_col + 1):
                    cell = sheet.cell(row=row, column=col)
                    if font_updates:
                        updated_font = copy(cell.font) if cell.font else Font()
                        for attr, value in font_updates.items():
                            setattr(updated_font, attr, value)
                        cell.font = updated_font
                    if fill:
                        cell.fill = fill
                    if border:
                        cell.border = border
                    if align:
                        cell.alignment = align
                    if protect:
                        cell.protection = protect
                    if number_format:
                        cell.number_format = number_format

            if merge_cells and end_cell:
                try:
                    sheet.merge_cells(f"{start_cell}:{end_cell}")
                except ValueError as e:
                    return {
                        "status": "error",
                        "message": f"Failed to merge cells: {str(e)}",
                    }

            range_str = f"{start_cell}:{end_cell}" if end_cell else start_cell
            if conditional_format:
                cf_dict = (
                    conditional_format.model_dump(exclude_none=True)
                    if isinstance(conditional_format, ConditionalFormatSpec)
                    else conditional_format
                )
                cf_err = _apply_conditional_formatting(sheet, range_str, cf_dict)
                if cf_err is not None:
                    return cf_err

            atomic_save(wb, filename)
            return {
                "status": "success",
                "message": f"Applied formatting to range {range_str}",
                "range": range_str,
            }
    except Exception as e:
        return {"status": "error", "message": str(e)}
