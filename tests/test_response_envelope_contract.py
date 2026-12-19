"""Contract tests for unified response envelopes, error schemas, and compaction."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any
from unittest.mock import patch

import openpyxl
import pytest

from excel_mcp.tools.compound_tools import (
    excel_analytics,
    excel_data,
    excel_format,
    excel_formula,
    excel_workbook,
)
from excel_mcp.tools.register_tools import register_all_tools
from excel_mcp.utils.responses import compact_payload, error_response, success_response

FORBIDDEN_KEYS = frozenset(
    {
        "details",
        "active_sheet",
        "pivot_sheet",
        "sheet",
        "extends_beyond_data",
        "size_kb",
    }
)
REQUIRED_ERROR_KEYS = frozenset(
    {"status", "message", "error_type", "operation", "filename"}
)


class _ToolCollector:
    def __init__(self) -> None:
        self.tools: dict[str, Any] = {}

    def tool(self, name: str, annotations: object = None) -> Any:
        def _decorator(fn: Any) -> Any:
            self.tools[name] = fn
            return fn

        return _decorator


def _assert_no_forbidden_keys_or_none_dict_values(
    value: Any, *, path: str = "$"
) -> None:
    if isinstance(value, dict):
        for key, item in value.items():
            assert key not in FORBIDDEN_KEYS, f"Forbidden key '{key}' at {path}"
            assert item is not None, f"Unexpected None value for key '{key}' at {path}"
            _assert_no_forbidden_keys_or_none_dict_values(item, path=f"{path}.{key}")
    elif isinstance(value, list):
        for idx, item in enumerate(value):
            if isinstance(item, dict | list):
                _assert_no_forbidden_keys_or_none_dict_values(
                    item, path=f"{path}[{idx}]"
                )


def _assert_success_contract(tool_name: str, result: dict[str, Any]) -> None:
    assert isinstance(result, dict), f"{tool_name} did not return dict"
    assert result.get("status") == "success", f"{tool_name} failed: {result}"
    assert "data" in result, f"{tool_name} missing 'data' envelope: {result}"
    _assert_no_forbidden_keys_or_none_dict_values(result, path=tool_name)


def _assert_error_contract(tool_name: str, result: dict[str, Any]) -> None:
    assert isinstance(result, dict), f"{tool_name} error did not return dict"
    assert result.get("status") == "error", f"{tool_name} expected error: {result}"
    missing = REQUIRED_ERROR_KEYS - set(result.keys())
    assert not missing, f"{tool_name} error missing keys {missing}: {result}"
    assert isinstance(result["error_type"], str) and result["error_type"]
    assert isinstance(result["operation"], str) and result["operation"]
    assert isinstance(result["message"], str) and result["message"]


def _seed_sample_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.append(["Region", "Sales", "Note"])
    ws.append(["North", 100, "ok"])
    ws.append(["South", 200, "ok"])
    ws2 = wb.create_sheet("Extra")
    ws2["A1"] = "Extra"
    wb.save(path)
    wb.close()


def test_response_helpers_unit() -> None:
    ok = success_response({"sheet_name": "S1"}, message="Done")
    assert ok == {"status": "success", "data": {"sheet_name": "S1"}, "message": "Done"}
    ok_no_msg = success_response({"sheet_name": "S1"})
    assert ok_no_msg == {"status": "success", "data": {"sheet_name": "S1"}}

    err = error_response(ValueError("bad"), filename="a.xlsx", operation="op")
    assert err["status"] == "error"
    assert err["error_type"] == "ValueError"
    assert err["filename"] == "a.xlsx"
    assert err["operation"] == "op"

    compacted = compact_payload(
        {
            "a": 1,
            "b": None,
            "nested": {"x": None, "y": "ok"},
            "matrix": [[1, None, "a"], [None, 2, None]],
            "items": [{"k": 1, "drop": None}],
        }
    )
    assert compacted == {
        "a": 1,
        "nested": {"y": "ok"},
        "matrix": [[1, None, "a"], [None, 2, None]],
        "items": [{"k": 1}],
    }


def test_all_33_canonical_tools_success_and_error_contracts(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Every registered canonical tool must honor unified success and error envelopes."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))

    collector = _ToolCollector()
    register_all_tools(collector, mode="full")
    tools = collector.tools
    assert len(tools) == 33

    wb_main = tmp_path / "main.xlsx"
    wb_created = tmp_path / "created.xlsx"
    wb_built = tmp_path / "built.xlsx"
    _seed_sample_workbook(wb_main)

    success_calls: dict[str, dict[str, Any]] = {
        "excel_build_workbook": {
            "filename": str(wb_built),
            "sheets": [
                {"name": "Summary", "headers": ["Item", "Amount"], "rows": [["A", 10]]}
            ],
        },
        "excel_get_workbook_outline": {"filename": str(wb_main)},
        "excel_batch_write_data": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "start_cell": "A5",
            "data_matrix": [["West", 300, "ok"]],
        },
        "excel_create_workbook": {"filename": str(wb_created)},
        "excel_list_documents": {},
        "excel_get_workbook_metadata": {
            "filename": str(wb_main),
            "include_ranges": False,
        },
        "excel_create_worksheet": {
            "filename": str(wb_main),
            "sheet_name": "AddedSheet",
        },
        "excel_copy_worksheet": {
            "filename": str(wb_main),
            "source_sheet": "Data",
            "target_sheet": "DataCopy",
        },
        "excel_rename_worksheet": {
            "filename": str(wb_main),
            "old_name": "DataCopy",
            "new_name": "DataRenamed",
        },
        "excel_delete_worksheet": {
            "filename": str(wb_main),
            "sheet_name": "DataRenamed",
        },
        "excel_write_data": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "data": [["East", 150, "ok"]],
            "start_cell": "A6",
        },
        "excel_read_data": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "start_cell": "A1",
            "end_cell": "C3",
        },
        "excel_append_rows": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "rows": [["Central", 175, "ok"]],
        },
        "excel_copy_range": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "source_start": "A1",
            "source_end": "B2",
            "target_start": "E1",
        },
        "excel_delete_range": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "start_cell": "E1",
            "end_cell": "F2",
        },
        "excel_merge_cells": {
            "filename": str(wb_main),
            "sheet_name": "Extra",
            "start_cell": "A1",
            "end_cell": "B1",
        },
        "excel_unmerge_cells": {
            "filename": str(wb_main),
            "sheet_name": "Extra",
            "start_cell": "A1",
            "end_cell": "B1",
        },
        "excel_insert_rows_columns": {
            "filename": str(wb_main),
            "sheet_name": "Extra",
            "dimension": "row",
            "index": 2,
            "amount": 1,
        },
        "excel_delete_rows_columns": {
            "filename": str(wb_main),
            "sheet_name": "Extra",
            "dimension": "row",
            "index": 2,
            "amount": 1,
        },
        "excel_sort_range": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "range_string": "A1:C3",
            "key_column": "Sales",
        },
        "excel_validate_range": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "start_cell": "A1",
            "end_cell": "B2",
        },
        "excel_find_cells": {
            "filename": str(wb_main),
            "query": "North",
        },
        "excel_profile_sheet": {
            "filename": str(wb_main),
            "sheet_name": "Data",
        },
        "excel_format_range": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "start_cell": "A1",
            "end_cell": "C1",
            "bold": True,
        },
        "excel_format_sheet": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "freeze_panes": "A2",
        },
        "excel_create_table": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "range_string": "A1:C3",
            "table_name": "SalesTable",
        },
        "excel_add_data_validation": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "cell_range": "A2:A3",
            "validation_type": "list",
            "formula1": '"North,South"',
        },
        "excel_protect_sheet": {
            "filename": str(wb_main),
            "sheet_name": "Extra",
            "enabled": True,
        },
        "excel_configure_page_setup": {
            "filename": str(wb_main),
            "sheet_name": "Data",
        },
        "excel_validate_formula_syntax": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "cell": "B8",
            "formula": "=SUM(B2:B3)",
        },
        "excel_apply_formula": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "cell": "B8",
            "formula": "=SUM(B2:B3)",
        },
        "excel_create_chart": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "data_range": "A1:B3",
            "chart_type": "bar",
            "target_cell": "E5",
        },
        "excel_create_pivot_table": {
            "filename": str(wb_main),
            "sheet_name": "Data",
            "data_range": "A1:B3",
            "rows": ["Region"],
            "values": ["Sales"],
        },
    }

    assert set(success_calls.keys()) == set(tools.keys())

    for name, kwargs in success_calls.items():
        res = tools[name](**kwargs)
        _assert_success_contract(name, res)

    # Verify error contract across all 33 canonical tools
    bad_path = "../outside_forbidden.xlsx"
    for name, fn in tools.items():
        if name == "excel_list_documents":
            with patch(
                "excel_mcp.tools.excel_tools.list_excel_files_in_directory",
                side_effect=FileNotFoundError("Configured directory not found"),
            ):
                err = fn()
        else:
            err_kwargs = dict(success_calls[name])
            err_kwargs["filename"] = bad_path
            err = fn(**err_kwargs)
        _assert_error_contract(name, err)


def test_specific_tool_error_paths_preserve_error_type(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Manual error paths replaced by typed exceptions must emit error_type."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    wb_path = tmp_path / "errors.xlsx"
    _seed_sample_workbook(wb_path)

    # Empty read range -> DataError
    empty_wb = tmp_path / "empty.xlsx"
    openpyxl.Workbook().save(empty_wb)
    res_read = excel_data("read", str(empty_wb), {"sheet_name": "Sheet"})
    _assert_error_contract("excel_read_data", res_read)
    assert res_read["error_type"] == "DataError"

    # Missing query in find_cells -> ValidationError
    res_find = excel_data("find_cells", str(wb_path), {})
    _assert_error_contract("excel_find_cells", res_find)
    assert res_find["error_type"] == "ValidationError"

    # Invalid chart type -> ValidationError
    res_chart = excel_analytics(
        "create_chart",
        str(wb_path),
        {
            "sheet_name": "Data",
            "data_range": "A1:B3",
            "chart_type": "radar",
            "target_cell": "E2",
        },
    )
    _assert_error_contract("excel_create_chart", res_chart)
    assert res_chart["error_type"] == "ValidationError"

    # Invalid pivot aggregation -> ValidationError
    res_pivot = excel_analytics(
        "create_pivot_table",
        str(wb_path),
        {
            "sheet_name": "Data",
            "data_range": "A1:B3",
            "rows": ["Region"],
            "values": ["Sales"],
            "agg_func": "invalid",
        },
    )
    _assert_error_contract("excel_create_pivot_table", res_pivot)
    assert res_pivot["error_type"] == "ValidationError"

    # Out-of-bounds validate_range -> RangeError
    res_val = excel_data(
        "validate_range",
        str(wb_path),
        {"sheet_name": "Data", "start_cell": "Z99"},
    )
    _assert_error_contract("excel_validate_range", res_val)
    assert res_val["error_type"] == "RangeError"


def test_all_5_compound_dispatchers_error_contract() -> None:
    """All 5 compound dispatchers must emit error_type, operation, and filename."""
    for name, fn in (
        ("excel_workbook", excel_workbook),
        ("excel_data", excel_data),
        ("excel_format", excel_format),
        ("excel_formula", excel_formula),
        ("excel_analytics", excel_analytics),
    ):
        err = fn("nonexistent_action")  # type: ignore[arg-type]
        _assert_error_contract(name, err)
        assert err["error_type"] == "ValidationError"


def test_compaction_omits_none_keys_and_preserves_empty_matrix_cells(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """tool_guard omits None keys in metadata/page_setup while keeping None cells in read_data."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    wb_path = tmp_path / "sparse.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Grid"
    ws["A1"] = "Header"
    ws["B1"] = None
    ws["C1"] = "Value"
    ws["A2"] = "Row1"
    ws["B2"] = None
    ws["C2"] = 42
    wb.save(wb_path)
    wb.close()

    meta = excel_workbook("metadata", str(wb_path), {"include_ranges": False})
    _assert_success_contract("excel_get_workbook_metadata", meta)
    assert "used_ranges" not in meta["data"]

    page = excel_format("configure_page_setup", str(wb_path), {"sheet_name": "Grid"})
    _assert_success_contract("excel_configure_page_setup", page)
    assert page["data"]["sheet_name"] == "Grid"
    assert "print_area" not in page["data"]
    assert "print_title_rows" not in page["data"]

    read_res = excel_data(
        "read",
        str(wb_path),
        {"sheet_name": "Grid", "start_cell": "A1", "end_cell": "C2"},
    )
    _assert_success_contract("excel_read_data", read_res)
    assert read_res["data"] == [["Header", None, "Value"], ["Row1", None, 42]]


def test_list_excel_documents_reduces_payload_over_50_percent_for_20_workbooks(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """list_excel_documents on 20 workbooks in a deep directory reduces size >50% vs 3,875 chars."""
    deep_dir = tmp_path / "workspace" / "finance" / "reports" / "2026" / "quarter4"
    deep_dir.mkdir(parents=True)
    for idx in range(1, 21):
        (deep_dir / f"financial_report_{idx:02d}.xlsx").write_bytes(
            b"PK\x03\x04" + b"0" * 512
        )

    monkeypatch.setenv("EXCEL_MCP_DIRS", str(deep_dir))
    res = excel_workbook("list")
    _assert_success_contract("excel_list_documents", res)
    assert res["data"]["count"] == 20
    assert len(res["data"]["directories"]) == 1
    assert res["data"]["directories"][0]["directory"] == str(deep_dir.resolve())

    serialized = json.dumps(res)
    baseline_chars = 3875
    reduction_pct = (baseline_chars - len(serialized)) / baseline_chars * 100
    assert reduction_pct > 50.0, (
        f"Expected >50% reduction vs {baseline_chars} chars, got {len(serialized)} chars ({reduction_pct:.1f}%)"
    )
