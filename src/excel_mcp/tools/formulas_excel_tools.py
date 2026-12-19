"""Formula validation and application tools for Excel MCP Server."""

from __future__ import annotations


from excel_mcp.core.calculations import (
    apply_formula,
    validate_formula_in_cell_operation,
)
from excel_mcp.models.response_models import (
    ApplyFormulaResult,
    FormulaValidationResult,
    ToolErrorDetail,
    ToolResponse,
)
from excel_mcp.utils.guards import tool_guard


@tool_guard(path_param="filename", read_only=True)
def validate_formula_syntax(
    filename: str,
    sheet_name: str,
    cell: str,
    formula: str,
) -> ToolResponse[FormulaValidationResult]:
    """Validate the syntax of an Excel formula without writing it to a cell.

    Context for AI/LLM:
        Use this as a crucial pre-flight check before applying a formula, especially if the formula is user-supplied or dynamically generated. This prevents writing invalid formulas to the sheet, which could corrupt calculations.

    Args:
        filename (str): Path to the Excel workbook.
        sheet_name (str): The worksheet context for the validation.
        cell (str): The cell reference to use as context for the formula.
        formula (str): The Excel formula string to validate (must start with '=').

    Returns:
        ToolResponse[FormulaValidationResult]: Typed validation result with status and message.
    """
    res = validate_formula_in_cell_operation(filename, sheet_name, cell, formula)
    if res.get("status") != "success":
        return ToolResponse(
            status="error",
            message=str(res.get("message", "Formula validation failed")),
            error=ToolErrorDetail(
                error_type="ValidationError",
                operation="validate_formula_syntax",
                filename=filename,
            ),
        )
    return ToolResponse(
        status="success",
        data=FormulaValidationResult(
            valid=bool(res.get("valid", True)),
            cell=str(res["cell"]),
            formula=str(res["formula"]),
        ),
        message=res.get("message"),
    )


@tool_guard(path_param="filename")
def apply_formula_excel(
    filename: str,
    sheet_name: str,
    cell: str,
    formula: str,
) -> ToolResponse[ApplyFormulaResult]:
    """Apply a validated Excel formula to a specific cell in a worksheet.

    Context for AI/LLM:
        Use this tool to perform calculations within Excel by programmatically inserting formulas. It's ideal for automating summaries, financial models, or any task requiring dynamic calculations based on other cell values.

    Args:
        filename (str): Path to the Excel workbook.
        sheet_name (str): The name of the worksheet where the formula will be applied.
        cell (str): The cell reference to write the formula to (e.g., "A1").
        formula (str): The Excel formula to apply (e.g., "=SUM(A1:A10)").

    Returns:
        ToolResponse[ApplyFormulaResult]: Typed response indicating success or failure, with cell and formula details.
    """
    res = apply_formula(filename, sheet_name, cell, formula)
    return ToolResponse(
        status="success",
        data=ApplyFormulaResult(
            cell=str(res["cell"]),
            formula=str(res["formula"]),
        ),
        message=res.get("message"),
    )
