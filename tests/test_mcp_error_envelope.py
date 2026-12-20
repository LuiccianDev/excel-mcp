"""MCP contract tests for isError signaling and canonical error envelopes."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import openpyxl
import pytest
from fastmcp import Client
from fastmcp.tools import ToolResult

from excel_mcp.exceptions.exception_tools import (
    CANONICAL_ERROR_KEYS,
    build_error_response,
    normalize_error_payload,
)
from excel_mcp.server import create_server


REQUIRED_ENVELOPE_KEYS = {"status", "message", "error_type", "operation"}



def _extract_payload(res: Any) -> dict[str, Any]:
    if res.structured_content is not None:
        return res.structured_content
    import json
    assert res.content and getattr(res.content[0], "text", None)
    return json.loads(res.content[0].text)


def _assert_canonical_error(
    payload: Any,
    *,
    expected_operation: str,
    expected_error_type: str | None = None,
) -> dict[str, Any]:
    assert isinstance(payload, dict), f"Expected dict payload, got {type(payload)}"
    keys = set(payload.keys())
    assert REQUIRED_ENVELOPE_KEYS.issubset(keys), f"Missing required keys: {keys}"
    assert keys.issubset(CANONICAL_ERROR_KEYS), f"Unexpected extra keys: {keys}"
    assert payload["status"] == "error"
    assert isinstance(payload["message"], str) and payload["message"].strip()
    assert isinstance(payload["error_type"], str) and payload["error_type"].strip()
    assert payload["operation"] == expected_operation
    if expected_error_type is not None:
        assert payload["error_type"] == expected_error_type
    if "details" in payload:
        assert isinstance(payload["details"], dict) and payload["details"]
    if "filename" in payload:
        assert isinstance(payload["filename"], str)
    return payload


def _create_sample_workbook(path: Path, *, empty: bool = False) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    if not empty:
        ws["A1"] = "Region"
        ws["B1"] = "Sales"
        ws["A2"] = "North"
        ws["B2"] = 100
    wb.save(path)
    wb.close()


def test_build_and_normalize_error_envelope_helpers() -> None:
    """Verify build_error_response and normalize_error_payload enforce canonical schema."""
    built = build_error_response(
        "Missing file",
        error_type="FileNotFoundError",
        operation="excel_read_data",
        filename="missing.xlsx",
        details={"hint": "check path"},
    )
    assert built == {
        "status": "error",
        "message": "Missing file",
        "error_type": "FileNotFoundError",
        "operation": "excel_read_data",
        "filename": "missing.xlsx",
        "details": {"hint": "check path"},
    }

    minimal = build_error_response("Oops")
    assert set(minimal.keys()) == REQUIRED_ENVELOPE_KEYS
    assert minimal["error_type"] == "ToolError"
    assert minimal["operation"] == "unknown"

    normalized = normalize_error_payload(
        {
            "status": "error",
            "error": "Legacy error cause",
            "operation": "internal_python_fn",
            "extra_hint": [1, 2],
        },
        operation="excel_create_pivot_table",
        filename="report.xlsx",
    )
    assert normalized == {
        "status": "error",
        "message": "Legacy error cause",
        "error_type": "ToolError",
        "operation": "excel_create_pivot_table",
        "filename": "report.xlsx",
        "details": {"extra_hint": [1, 2]},
    }


@pytest.mark.asyncio
async def test_full_mode_errors_set_is_error_and_canonical_operation(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """All error responses in full mode must return is_error=True with canonical MCP operation."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    sample = tmp_path / "sample.xlsx"
    _create_sample_workbook(sample)

    server = create_server(mode="full")
    async with Client(server) as client:
        # 1. Missing file via excel_read_data (operation must be excel_read_data, not read_data_from_excel)
        res_missing = await client.call_tool(
            "excel_read_data",
            {"filename": str(tmp_path / "does_not_exist.xlsx"), "sheet_name": "Data"},
            raise_on_error=False,
        )
        assert res_missing.is_error is True
        err_missing = _assert_canonical_error(
            _extract_payload(res_missing),
            expected_operation="excel_read_data",
        )
        assert "read_data_from_excel" not in json.dumps(err_missing)

        # 2. Path traversal denied via tool_guard
        res_denied = await client.call_tool(
            "excel_read_data",
            {"filename": "../outside.xlsx", "sheet_name": "Data"},
            raise_on_error=False,
        )
        assert res_denied.is_error is True
        err_denied = _assert_canonical_error(
            _extract_payload(res_denied),
            expected_operation="excel_read_data",
            expected_error_type="PermissionError",
        )
        assert "read_data_from_excel" not in json.dumps(err_denied)

        # 3. Core dict error from excel_create_pivot_table (no 'error' key, real cause in 'message')
        res_pivot = await client.call_tool(
            "excel_create_pivot_table",
            {
                "filename": str(sample),
                "sheet_name": "MissingSheet",
                "data_range": "A1:B2",
                "rows": ["Region"],
                "values": ["Sales"],
            },
            raise_on_error=False,
        )
        assert res_pivot.is_error is True
        err_pivot = _assert_canonical_error(
            _extract_payload(res_pivot),
            expected_operation="excel_create_pivot_table",
            expected_error_type="ValidationError",
        )
        assert "error" not in err_pivot
        assert "not found" in err_pivot["message"]
        assert "Failed to create pivot table" not in err_pivot["message"]

        # 4. Schema validation error (missing required arg) must not leak Python fn.__name__
        res_schema = await client.call_tool(
            "excel_read_data",
            {"filename": str(sample)},
            raise_on_error=False,
        )
        assert res_schema.is_error is True
        err_schema = _assert_canonical_error(
            _extract_payload(res_schema),
            expected_operation="excel_read_data",
            expected_error_type="ValidationError",
        )
        assert "read_data_from_excel" not in err_schema["message"]


@pytest.mark.asyncio
async def test_compound_mode_errors_set_is_error_and_details(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """All error responses in compound mode must return is_error=True, excel_<group>.<action>, and details."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    sample = tmp_path / "sample.xlsx"
    _create_sample_workbook(sample)

    server = create_server(mode="compound")
    async with Client(server) as client:
        # 1. Missing file in compound excel_data.read
        res_missing = await client.call_tool(
            "excel_data",
            {
                "action": "read",
                "filename": str(tmp_path / "missing.xlsx"),
                "params": {"sheet_name": "Data"},
            },
            raise_on_error=False,
        )
        assert res_missing.is_error is True
        err_missing = _assert_canonical_error(
            _extract_payload(res_missing),
            expected_operation="excel_data.read",
        )
        assert "read_data_from_excel" not in json.dumps(err_missing)

        # 2. Unknown parameter in params -> details.accepted_parameters
        res_unknown_param = await client.call_tool(
            "excel_formula",
            {
                "action": "validate",
                "filename": str(sample),
                "params": {"not_a_param": 123},
            },
            raise_on_error=False,
        )
        assert res_unknown_param.is_error is True
        err_unknown = _assert_canonical_error(
            _extract_payload(res_unknown_param),
            expected_operation="excel_formula.validate",
            expected_error_type="ValidationError",
        )
        assert "accepted_parameters" in err_unknown["details"]

        # 3. Missing required parameter in params -> details.accepted_parameters
        res_missing_param = await client.call_tool(
            "excel_formula",
            {
                "action": "validate",
                "filename": str(sample),
                "params": {},
            },
            raise_on_error=False,
        )
        assert res_missing_param.is_error is True
        err_missing_param = _assert_canonical_error(
            _extract_payload(res_missing_param),
            expected_operation="excel_formula.validate",
            expected_error_type="ValidationError",
        )
        assert "accepted_parameters" in err_missing_param["details"]

        # 4. Pivot error in compound mode -> real cause in message, no 'error' key
        res_pivot = await client.call_tool(
            "excel_analytics",
            {
                "action": "create_pivot_table",
                "filename": str(sample),
                "params": {
                    "sheet_name": "Data",
                    "data_range": "A1:B2",
                    "rows": ["Region"],
                    "values": ["Sales"],
                    "agg_func": "invalid_agg",
                },
            },
            raise_on_error=False,
        )
        assert res_pivot.is_error is True
        err_pivot = _assert_canonical_error(
            _extract_payload(res_pivot),
            expected_operation="excel_analytics.create_pivot_table",
            expected_error_type="ValidationError",
        )
        assert "agg_func" in err_pivot["message"]


@pytest.mark.asyncio
async def test_empty_range_read_returns_success_and_is_error_false(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Reading an empty range on a valid sheet must succeed with data=[] and is_error=False."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    empty_file = tmp_path / "empty.xlsx"
    _create_sample_workbook(empty_file, empty=True)

    full_server = create_server(mode="full")
    async with Client(full_server) as client:
        res_full = await client.call_tool(
            "excel_read_data",
            {"filename": str(empty_file), "sheet_name": "Data", "start_cell": "A1"},
            raise_on_error=False,
        )
        assert res_full.is_error is False
        payload_full = _extract_payload(res_full)
        assert payload_full is not None
        assert payload_full["status"] == "success"
        assert payload_full["rows"] == []

    compound_server = create_server(mode="compound")
    async with Client(compound_server) as client:
        res_compound = await client.call_tool(
            "excel_data",
            {
                "action": "read",
                "filename": str(empty_file),
                "params": {"sheet_name": "Data", "start_cell": "A1"},
            },
            raise_on_error=False,
        )
        assert res_compound.is_error is False
        payload_compound = _extract_payload(res_compound)
        assert payload_compound is not None
        assert payload_compound["status"] == "success"
        assert payload_compound["rows"] == []


@pytest.mark.asyncio
async def test_middleware_catches_unhandled_exception_without_traceback(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Uncaught tool exceptions must be converted to ToolResult(is_error=True) with no traceback."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    server = create_server(mode="full")

    @server.tool(name="excel_test_boom")
    def _internal_boom_fn(filename: str) -> dict[str, Any]:
        raise RuntimeError("unexpected failure")

    @server.tool(name="excel_test_raw_error")
    def _internal_raw_err() -> ToolResult:
        return ToolResult(content="plain text error", is_error=True)

    async with Client(server) as client:
        res = await client.call_tool(
            "excel_test_boom", {"filename": "x.xlsx"}, raise_on_error=False
        )
        assert res.is_error is True
        err = _assert_canonical_error(
            _extract_payload(res),
            expected_operation="excel_test_boom",
            expected_error_type="RuntimeError",
        )
        assert err["message"] == "unexpected failure"
        assert err["filename"] == "x.xlsx"
        assert "Traceback" not in err["message"]
        assert "_internal_boom_fn" not in json.dumps(err)

        res_raw = await client.call_tool(
            "excel_test_raw_error", {}, raise_on_error=False
        )
        assert res_raw.is_error is True
        err_raw = _assert_canonical_error(
            _extract_payload(res_raw),
            expected_operation="excel_test_raw_error",
            expected_error_type="ToolError",
        )
        assert err_raw["message"] == "plain text error"


@pytest.mark.asyncio
async def test_metrics_middleware_observes_error_tool_result(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """_MetricsMiddleware must observe ToolResult(is_error=True) and log status='error' and error_type."""
    metrics_file = tmp_path / "metrics.jsonl"
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))

    server = create_server(mode="full")
    async with Client(server) as client:
        res = await client.call_tool(
            "excel_read_data",
            {"filename": "../outside.xlsx", "sheet_name": "Data"},
            raise_on_error=False,
        )
        assert res.is_error is True

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) == 1
    assert records[0]["tool"] == "excel_read_data"
    assert records[0]["status"] == "error"
    assert records[0]["error_type"] == "PermissionError"
