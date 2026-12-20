"""Tests for the unified pagination contract and per-tool response budgets."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from excel_mcp.core.data import read_excel_range
from excel_mcp.core.workbook import get_workbook_info
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.utils.file_utils import list_excel_files_in_directory
from excel_mcp.utils.pagination import (
    build_pagination_metadata,
    estimate_json_bytes,
    truncate_text,
    validate_limit,
    validate_max_bytes,
    validate_max_chars,
    validate_offset,
)


def _create_sales_workbook(path: Path, num_rows: int = 500) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sales"
    ws.append(["ID", "Region", "Notes"])
    for i in range(1, num_rows):
        ws.append([i, f"Region-{i % 5}", f"Row {i} payload"])
    wb.save(path)
    wb.close()
    return path


class TestPaginationUtilities:
    def test_validate_offset_and_limit(self) -> None:
        assert validate_offset(0) == 0
        assert validate_offset(10) == 10
        assert validate_limit(None, default=50, maximum=200) == 50
        assert validate_limit(25, default=50, maximum=200) == 25
        with pytest.raises(ValidationError):
            validate_offset(-1)
        with pytest.raises(ValidationError):
            validate_offset(True)
        with pytest.raises(ValidationError):
            validate_limit(0, default=50, maximum=200)
        with pytest.raises(ValidationError):
            validate_limit(201, default=50, maximum=200)

    def test_validate_chars_and_bytes(self) -> None:
        assert validate_max_chars(None, default=100) == 100
        assert validate_max_chars(40, default=100) == 40
        assert validate_max_bytes(None, default=4096, maximum=65536) == 4096
        with pytest.raises(ValidationError):
            validate_max_chars(0, default=100)
        with pytest.raises(ValidationError):
            validate_max_bytes(70000, default=4096, maximum=65536)

    def test_truncate_text_and_estimate_bytes(self) -> None:
        val, was_trunc = truncate_text("hello world", 8)
        assert was_trunc is True
        assert val == "hello..."
        same, was_trunc2 = truncate_text("ok", 10)
        assert was_trunc2 is False
        assert same == "ok"
        assert estimate_json_bytes({"a": "b"}) > 0

    def test_build_pagination_metadata(self) -> None:
        meta = build_pagination_metadata(
            offset=10,
            limit=5,
            returned=5,
            total=20,
            has_more=True,
            truncated=True,
            next_offset=15,
            next_cursor="15",
        )
        assert meta["has_more"] is True
        assert meta["next_offset"] == 15
        assert meta["next_cursor"] == "15"


def test_core_read_excel_range_pagination_and_budgets(tmp_path: Path) -> None:
    wb_path = _create_sales_workbook(tmp_path / "sales_500.xlsx", num_rows=500)
    page1 = read_excel_range(wb_path, "Sales", limit=25, return_metadata=True)
    assert page1.rows_returned == 25
    assert page1.total_rows == 500
    assert page1.has_more is True
    assert page1.next_offset == 25

    page_bytes = read_excel_range(
        wb_path, "Sales", limit=100, max_bytes=350, return_metadata=True
    )
    assert page_bytes.truncated is True
    assert page_bytes.has_more is True
    assert 1 <= page_bytes.rows_returned < 100


def test_workbook_info_and_list_files_pagination(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    for i in range(4):
        wb = openpyxl.Workbook()
        wb.active.title = "S1"
        for s in range(2, 5):
            wb.create_sheet(f"S{s}")
        wb.save(tmp_path / f"book_{i}.xlsx")
        wb.close()

    info = get_workbook_info(
        str(tmp_path / "book_0.xlsx"), sheet_offset=0, sheet_limit=2
    )
    assert info["total_sheets"] == 4
    assert len(info["sheets"]) == 2
    assert info["has_more"] is True

    listing = list_excel_files_in_directory(offset=0, limit=2, return_metadata=True)
    assert listing.total_count == 4
    assert listing.count == 2
    assert listing.has_more is True
