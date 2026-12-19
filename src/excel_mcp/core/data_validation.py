"""Worksheet data validation rules for Excel MCP Server.

Creates openpyxl-native :class:`~openpyxl.worksheet.datavalidation.DataValidation`
rules so generated workbooks can constrain user input (dropdown lists, numeric
bounds, dates, text length and custom formulas) instead of relying on post-hoc
checks.
"""

from __future__ import annotations

from datetime import date
import re
from typing import Any, Final

from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.core._io import resolve_sheet, workbook_session
from excel_mcp.core.calculations import (
    FormulaSecurityError,
    validate_formula_secure,
)
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.utils.cell_utils import (
    MAX_EXCEL_ROWS,
    column_index_from_string,
    parse_cell_range,
)

VALID_VALIDATION_TYPES: Final[frozenset[str]] = frozenset(
    {"list", "whole", "decimal", "date", "time", "textLength", "custom"}
)
_OPERATORLESS_VALIDATION_TYPES: Final[frozenset[str]] = frozenset({"list", "custom"})

VALID_OPERATORS: Final[frozenset[str]] = frozenset(
    {
        "between",
        "notBetween",
        "equal",
        "notEqual",
        "greaterThan",
        "lessThan",
        "greaterThanOrEqual",
        "lessThanOrEqual",
    }
)

MAX_TITLE_LENGTH: Final[int] = 32
MAX_MESSAGE_LENGTH: Final[int] = 255
MAX_INLINE_LIST_LENGTH: Final[int] = 255

_SHEET_PREFIX_RE: Final[re.Pattern[str]] = re.compile(
    r"^(?:'(?:[^']|'')*'!|[A-Za-z0-9_.\-]+!)"
)
_COL_RANGE_RE: Final[re.Pattern[str]] = re.compile(
    r"^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$"
)
_ROW_RANGE_RE: Final[re.Pattern[str]] = re.compile(
    r"^\$?([1-9][0-9]*):\$?([1-9][0-9]*)$"
)
_NAMED_RANGE_RE: Final[re.Pattern[str]] = re.compile(r"^[A-Za-z_\\][A-Za-z0-9_.\\]*$")
_ISO_DATE_RE: Final[re.Pattern[str]] = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")


def _validate_text_limits(
    prompt_title: str | None,
    prompt: str | None,
    error_title: str | None,
    error_message: str | None,
) -> None:
    for field_name, value, limit in (
        ("prompt_title", prompt_title, MAX_TITLE_LENGTH),
        ("error_title", error_title, MAX_TITLE_LENGTH),
        ("prompt", prompt, MAX_MESSAGE_LENGTH),
        ("error_message", error_message, MAX_MESSAGE_LENGTH),
    ):
        if value is not None and len(value) > limit:
            raise ValidationError(
                f"Parameter '{field_name}' length ({len(value)}) exceeds Excel's "
                f"{limit}-character OOXML limit."
            )


def _strip_sheet_prefix(value: str) -> str:
    match = _SHEET_PREFIX_RE.match(value)
    return value[match.end() :] if match else value


def _is_cell_or_range_reference(value: str) -> bool:
    ref_part = _strip_sheet_prefix(value)
    if not ref_part:
        return False

    col_match = _COL_RANGE_RE.fullmatch(ref_part)
    if col_match:
        try:
            start_col = column_index_from_string(col_match.group(1))
            end_col = column_index_from_string(col_match.group(2))
            return start_col <= end_col
        except ValueError:
            return False

    row_match = _ROW_RANGE_RE.fullmatch(ref_part)
    if row_match:
        start_row = int(row_match.group(1))
        end_row = int(row_match.group(2))
        return 1 <= start_row <= end_row <= MAX_EXCEL_ROWS

    try:
        parse_cell_range(ref_part.replace("$", ""))
        return True
    except ValueError:
        return False


def _is_named_range_reference(value: str) -> bool:
    name_part = _strip_sheet_prefix(value)
    return bool(
        name_part
        and len(name_part) <= MAX_INLINE_LIST_LENGTH
        and _NAMED_RANGE_RE.fullmatch(name_part)
    )


def _normalize_list_formula(formula: str) -> str:
    stripped = formula.strip()
    if stripped.startswith("="):
        return formula

    if len(stripped) >= 2 and stripped.startswith('"') and stripped.endswith('"'):
        inner = stripped[1:-1]
        if len(inner) > MAX_INLINE_LIST_LENGTH:
            raise ValidationError(
                f"Inline list validation length ({len(inner)}) exceeds Excel's "
                f"{MAX_INLINE_LIST_LENGTH}-character OOXML limit. "
                "Use a cell range reference instead."
            )
        return stripped

    if _is_cell_or_range_reference(stripped) or _is_named_range_reference(stripped):
        return stripped

    escaped = stripped.replace('"', '""')
    if len(escaped) > MAX_INLINE_LIST_LENGTH:
        raise ValidationError(
            f"Inline list validation length ({len(escaped)}) exceeds Excel's "
            f"{MAX_INLINE_LIST_LENGTH}-character OOXML limit. "
            "Use a cell range reference instead."
        )
    return f'"{escaped}"'


def _normalize_date_formula(formula: str) -> str:
    stripped = formula.strip()
    match = _ISO_DATE_RE.fullmatch(stripped)
    if not match:
        return formula

    year, month, day = int(match.group(1)), int(match.group(2)), int(match.group(3))
    try:
        date(year, month, day)
    except ValueError as exc:
        raise ValidationError(
            f"Invalid ISO date '{stripped}' in date validation: {exc}"
        ) from exc
    return f"DATE({year},{month},{day})"


def _validate_data_validation_params(
    cell_range: str,
    validation_type: str,
    operator: str | None,
    formula1: Any,
    formula2: Any,
    prompt_title: str | None = None,
    prompt: str | None = None,
    error_title: str | None = None,
    error_message: str | None = None,
) -> tuple[str, str | None]:
    if validation_type not in VALID_VALIDATION_TYPES:
        raise ValidationError(
            f"Unsupported validation type '{validation_type}'. "
            f"Expected one of: {', '.join(sorted(VALID_VALIDATION_TYPES))}."
        )

    is_operatorless = validation_type in _OPERATORLESS_VALIDATION_TYPES
    if operator is None:
        if not is_operatorless:
            raise ValidationError(
                f"Validation type '{validation_type}' requires an operator."
            )
    elif operator not in VALID_OPERATORS:
        raise ValidationError(
            f"Unsupported operator '{operator}'. "
            f"Expected one of: {', '.join(sorted(VALID_OPERATORS))}."
        )

    if formula1 is None or not str(formula1).strip():
        raise ValidationError(
            "Missing required parameter 'formula1' for the selected validation type."
        )

    if (
        not is_operatorless
        and operator in ("between", "notBetween")
        and (formula2 is None or not str(formula2).strip())
    ):
        raise ValidationError(
            f"Operator '{operator}' requires both 'formula1' and 'formula2'."
        )

    try:
        parse_cell_range(cell_range)
    except ValueError as exc:
        raise ValidationError(f"Invalid cell range '{cell_range}': {exc}") from exc

    _validate_text_limits(
        prompt_title=prompt_title,
        prompt=prompt,
        error_title=error_title,
        error_message=error_message,
    )

    norm_f1 = str(formula1)
    norm_f2 = str(formula2) if formula2 is not None and str(formula2) != "" else None

    is_valid, msg = validate_formula_secure(norm_f1)
    if not is_valid:
        raise FormulaSecurityError(f"Unsafe formula1 in data validation: {msg}")

    if norm_f2 is not None:
        is_valid_f2, msg_f2 = validate_formula_secure(norm_f2)
        if not is_valid_f2:
            raise FormulaSecurityError(f"Unsafe formula2 in data validation: {msg_f2}")

    if validation_type == "list":
        norm_f1 = _normalize_list_formula(norm_f1)
    elif validation_type == "date":
        norm_f1 = _normalize_date_formula(norm_f1)
        if norm_f2 is not None:
            norm_f2 = _normalize_date_formula(norm_f2)

    return norm_f1, norm_f2


def _attach_data_validation(
    ws: Worksheet,
    cell_range: str,
    validation_type: str,
    operator: str | None,
    norm_f1: str,
    norm_f2: str | None,
    allow_blank: bool,
    prompt_title: str | None,
    prompt: str | None,
    error_title: str | None,
    error_message: str | None,
) -> DataValidation:
    effective_operator = (
        None if validation_type in _OPERATORLESS_VALIDATION_TYPES else operator
    )
    validation = DataValidation(
        type=validation_type,
        operator=effective_operator,
        formula1=norm_f1,
        formula2=norm_f2,
        allow_blank=allow_blank,
        showErrorMessage=True,
    )
    validation.add(cell_range)

    if prompt_title or prompt:
        validation.promptTitle = prompt_title
        validation.prompt = prompt
        validation.showInputMessage = True
    if error_title or error_message:
        validation.errorTitle = error_title
        validation.error = error_message

    ws.add_data_validation(validation)
    return validation


def apply_data_validation_to_sheet(
    ws: Worksheet,
    cell_range: str,
    validation_type: str = "list",
    operator: str | None = "between",
    formula1: Any = None,
    formula2: Any = None,
    allow_blank: bool = True,
    prompt_title: str | None = None,
    prompt: str | None = None,
    error_title: str | None = None,
    error_message: str | None = None,
) -> DataValidation:
    """Validate parameters and attach a DataValidation rule to an open worksheet."""
    norm_f1, norm_f2 = _validate_data_validation_params(
        cell_range=cell_range,
        validation_type=validation_type,
        operator=operator,
        formula1=formula1,
        formula2=formula2,
        prompt_title=prompt_title,
        prompt=prompt,
        error_title=error_title,
        error_message=error_message,
    )
    return _attach_data_validation(
        ws=ws,
        cell_range=cell_range,
        validation_type=validation_type,
        operator=operator,
        norm_f1=norm_f1,
        norm_f2=norm_f2,
        allow_blank=allow_blank,
        prompt_title=prompt_title,
        prompt=prompt,
        error_title=error_title,
        error_message=error_message,
    )


def add_data_validation(
    filename: str,
    cell_range: str,
    validation_type: str,
    operator: str | None = "between",
    formula1: str | None = None,
    formula2: str | None = None,
    allow_blank: bool = True,
    prompt_title: str | None = None,
    prompt: str | None = None,
    error_title: str | None = None,
    error_message: str | None = None,
    sheet_name: str | None = None,
) -> dict[str, Any]:
    """Attach a data validation rule to a worksheet range."""
    norm_f1, norm_f2 = _validate_data_validation_params(
        cell_range=cell_range,
        validation_type=validation_type,
        operator=operator,
        formula1=formula1,
        formula2=formula2,
        prompt_title=prompt_title,
        prompt=prompt,
        error_title=error_title,
        error_message=error_message,
    )

    with workbook_session(filename, mode="edit") as wb:
        ws = resolve_sheet(wb, sheet_name)
        _attach_data_validation(
            ws=ws,
            cell_range=cell_range,
            validation_type=validation_type,
            operator=operator,
            norm_f1=norm_f1,
            norm_f2=norm_f2,
            allow_blank=allow_blank,
            prompt_title=prompt_title,
            prompt=prompt,
            error_title=error_title,
            error_message=error_message,
        )
        title = ws.title

    return {
        "sheet": title,
        "range": cell_range,
        "validation_type": validation_type,
        "operator": (
            None if validation_type in _OPERATORLESS_VALIDATION_TYPES else operator
        ),
    }
