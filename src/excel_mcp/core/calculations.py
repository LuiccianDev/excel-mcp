from collections.abc import Collection
from pathlib import Path
import re
from typing import Any

from excel_mcp.core._defined_names import get_defined_name_set
from excel_mcp.core._io import workbook_session
from excel_mcp.core.ooxml_formulas import serialize_formula_for_ooxml
from excel_mcp.exceptions.exception_core import (
    FormulaError,
    ValidationError,
    WorkbookError,
)
from excel_mcp.utils.cell_utils import (
    column_index_from_string,
    validate_cell_reference,
)
from excel_mcp.utils.validation_utils import (
    DANGEROUS_FUNCTIONS,
    FORMULA_PREFIX,
    INJECTION_PATTERNS,
    MAX_FORMULA_LENGTH,
    mask_formula_string_literals,
    validate_cell_value_secure,
    validate_formula,
    validate_formula_secure,
)

__all__ = [
    "DANGEROUS_FUNCTIONS",
    "FORMULA_PREFIX",
    "FormulaSecurityError",
    "INJECTION_PATTERNS",
    "MAX_FORMULA_LENGTH",
    "apply_formula",
    "apply_formula_secure",
    "assert_safe_cell_value",
    "validate_cell_value_secure",
    "validate_formula",
    "validate_formula_in_cell_operation",
    "validate_formula_secure",
]

_SECURITY_ERROR_PREFIXES = ("Dangerous", "Unsafe function", "Suspicious pattern")


class FormulaSecurityError(FormulaError):
    """Exception raised when formula fails security validation."""


def assert_safe_cell_value(value: Any, context: str) -> None:
    is_valid, msg = validate_cell_value_secure(value)
    if not is_valid:
        raise FormulaSecurityError(
            f"Formula security validation failed {context}: {msg}"
        )


_SHEET_NAME_PATTERN = r"(?:'(?:[^']|'')*'|[A-Za-z0-9_.]+)"
_SHEET_PREFIX_RE = re.compile(rf"{_SHEET_NAME_PATTERN}(?::{_SHEET_NAME_PATTERN})?!")
_IDENT_CHAR_RE = re.compile(r"[A-Za-z0-9_.]")
_CELL_TOKEN_PARTS_RE = re.compile(r"([A-Za-z]+)([0-9]+)")
_CELL_OR_RANGE_REF_RE = re.compile(
    r"(?<![A-Za-z0-9_.])\$?[A-Za-z]+\$?[0-9]+(?::\$?[A-Za-z]+\$?[0-9]+)?(?![A-Za-z0-9_(\[])"
)


def _scrub_structured_references(expr: str) -> str:
    """Remove balanced bracketed structured references (e.g. Table1[Amount], [@Col])."""
    if "[" not in expr:
        return expr

    result: list[str] = []
    idx = 0
    length = len(expr)

    while idx < length:
        if expr[idx] != "[":
            result.append(expr[idx])
            idx += 1
            continue

        depth = 1
        scan = idx + 1
        while scan < length and depth > 0:
            ch = expr[scan]
            if ch == "[":
                depth += 1
            elif ch == "]":
                depth -= 1
            scan += 1

        if depth == 0:
            while result and _IDENT_CHAR_RE.fullmatch(result[-1]):
                result.pop()
            idx = scan
        else:
            result.append(expr[idx:])
            break

    return "".join(result)


def _is_non_cell_named_identifier(token: str) -> bool:
    """Return True when an unanchored token's letter prefix exceeds Excel's XFD column limit."""
    if "$" in token:
        return False
    match = _CELL_TOKEN_PARTS_RE.fullmatch(token)
    if not match:
        return False
    try:
        column_index_from_string(match.group(1))
    except ValueError:
        return True
    return False


def _validate_formula_syntax_and_security(
    cell: str, formula: str, *, require_equals: bool
) -> str:
    if not validate_cell_reference(cell):
        raise ValidationError(f"Invalid cell reference: {cell}")

    stripped = formula.strip()
    if require_equals and not stripped.startswith("="):
        raise ValidationError("Invalid formula syntax: Formula must start with '='")

    normalized = stripped if stripped.startswith("=") else f"={stripped}"
    is_valid, message = validate_formula_secure(normalized)
    if not is_valid:
        if message.startswith(_SECURITY_ERROR_PREFIXES):
            raise FormulaSecurityError(f"Invalid formula: {message}")
        raise ValidationError(f"Invalid formula syntax: {message}")

    return normalized


def _validate_formula_references(
    normalized: str, defined_names: Collection[str] | None = None
) -> None:
    known_names = (
        {name.casefold() for name in defined_names} if defined_names else set()
    )
    scrubbed = mask_formula_string_literals(normalized)
    scrubbed = _scrub_structured_references(scrubbed)
    scrubbed = _SHEET_PREFIX_RE.sub("", scrubbed)
    for ref in _CELL_OR_RANGE_REF_RE.findall(scrubbed):
        if ":" in ref:
            raw_start, raw_end = ref.split(":", 1)
            start_ok = (
                "$" not in raw_start and raw_start.casefold() in known_names
            ) or validate_cell_reference(raw_start.replace("$", ""))
            end_ok = (
                "$" not in raw_end and raw_end.casefold() in known_names
            ) or validate_cell_reference(raw_end.replace("$", ""))
            if not (start_ok and end_ok):
                raise ValidationError(f"Invalid cell range reference in formula: {ref}")
        else:
            if "$" not in ref and ref.casefold() in known_names:
                continue
            if not validate_cell_reference(ref.replace("$", "")):
                raise ValidationError(f"Invalid cell reference in formula: {ref}")


def _validate_formula_body(
    cell: str,
    formula: str,
    *,
    require_equals: bool,
    defined_names: Collection[str] | None = None,
) -> str:
    normalized = _validate_formula_syntax_and_security(
        cell, formula, require_equals=require_equals
    )
    _validate_formula_references(normalized, defined_names=defined_names)
    return normalized


def _write_formula_cell(
    filename: str | Path,
    sheet_name: str,
    cell: str,
    formula: str,
) -> dict[str, Any]:
    normalized = _validate_formula_syntax_and_security(
        cell, formula, require_equals=False
    )
    with workbook_session(filename, mode="upsert", initial_sheet=None) as workbook:
        if sheet_name not in workbook.sheetnames:
            raise ValidationError(f"Sheet '{sheet_name}' not found")
        _validate_formula_references(
            normalized, defined_names=get_defined_name_set(workbook)
        )
        worksheet = workbook[sheet_name]

        try:
            worksheet[cell].value = serialize_formula_for_ooxml(formula)
        except Exception as e:
            raise FormulaError(f"Failed to apply formula to cell: {str(e)}") from e

    return {
        "status": "success",
        "message": f"Applied formula '{normalized}' to cell {cell}",
        "cell": cell,
        "formula": normalized,
    }


def apply_formula_secure(
    filename: str | Path,
    sheet_name: str,
    cell: str,
    formula: str,
) -> dict[str, Any]:
    """Validate syntax and security rules before writing a formula cell."""
    try:
        return _write_formula_cell(filename, sheet_name, cell, formula)
    except FormulaSecurityError as exc:
        return {
            "status": "error",
            "message": f"Security validation failed: {exc}",
            "security_error": True,
            "cell": cell,
        }
    except (FormulaError, ValidationError, WorkbookError) as exc:
        return {
            "status": "error",
            "message": str(exc),
            "cell": cell,
        }


def apply_formula(
    filename: str | Path,
    sheet_name: str,
    cell: str,
    formula: str,
) -> dict[str, Any]:
    """Validate and apply an Excel formula in a single workbook session."""
    return _write_formula_cell(filename, sheet_name, cell, formula)


def validate_formula_in_cell_operation(
    filepath: str, sheet_name: str, cell: str, formula: str
) -> dict[str, Any]:
    """Validate formula syntax, security, and referenced cells against an existing sheet."""
    try:
        normalized = _validate_formula_syntax_and_security(
            cell, formula, require_equals=True
        )
        with workbook_session(filepath, mode="read") as wb:
            if sheet_name not in wb.sheetnames:
                return {"status": "error", "message": f"Sheet '{sheet_name}' not found"}
            _validate_formula_references(
                normalized, defined_names=get_defined_name_set(wb)
            )
        return {
            "status": "success",
            "message": f"Formula '{formula}' is valid and ready to be applied to cell {cell}",
            "valid": True,
            "cell": cell,
            "formula": formula,
        }
    except Exception as exc:
        return {"status": "error", "message": str(exc)}
