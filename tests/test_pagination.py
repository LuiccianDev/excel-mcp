"""Tests for the unified pagination contract and per-tool response budgets."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import openpyxl
import pytest

from excel_mcp.core.data import read_excel_range
from excel_mcp.core.search import (
    MAX_SEARCH_RESULTS,
    find_cells_in_workbook,
    inspect_workbook_outline,
    profile_worksheet,
)
from excel_mcp.core.workbook import get_workbook_info
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.tools.analysis_tools import find_cells, profile_sheet
from excel_mcp.tools.batch_tools import get_workbook_outline
from excel_mcp.tools.compound_tools import excel_data, excel_workbook
from excel_mcp.tools.content_tools import read_data_from_excel
from excel_mcp.tools.excel_tools import list_excel_documents
from excel_mcp.tools.format_tools import get_workbook_metadata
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
    """Create a workbook with a 500-row Sales sheet for pagination tests."""
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sales"
    ws.append(["RowID", "Item", "Region", "Amount", "Notes"])
    for idx in range(1, num_rows):
        ws.append(
            [
                idx,
                f"Item-{idx:04d}",
                "North" if idx % 2 == 0 else "South",
                idx * 10.5,
                f"Standard order description for transaction #{idx:04d}",
            ]
        )
    wb.save(path)
    wb.close()
    return path


class TestPaginationUtilities:
    """Pure unit tests for src/excel_mcp/utils/pagination.py."""

    def test_validate_offset_accepts_non_negative_and_rejects_invalid(self) -> None:
        assert validate_offset(0) == 0
        assert validate_offset(25) == 25
        with pytest.raises(ValidationError, match="offset"):
            validate_offset(-1)
        with pytest.raises(ValidationError, match="offset"):
            validate_offset(True)

    def test_validate_limit_bounds_and_defaults(self) -> None:
        assert validate_limit(None, default=50, maximum=200) == 50
        assert validate_limit(10, default=50, maximum=200) == 10
        with pytest.raises(ValidationError, match="limit"):
            validate_limit(0, default=50, maximum=200)
        with pytest.raises(ValidationError, match="limit"):
            validate_limit(201, default=50, maximum=200)
        with pytest.raises(ValidationError, match="limit"):
            validate_limit(False, default=50, maximum=200)

    def test_validate_max_chars_and_max_bytes(self) -> None:
        assert validate_max_chars(None, default=100) == 100
        assert validate_max_chars(20, default=100) == 20
        with pytest.raises(ValidationError, match="max_cell_chars"):
            validate_max_chars(0)
        with pytest.raises(ValidationError, match="max_cell_chars"):
            validate_max_chars(True)

        assert validate_max_bytes(None, default=4096) == 4096
        assert validate_max_bytes(512, default=4096) == 512
        with pytest.raises(ValidationError, match="max_bytes"):
            validate_max_bytes(0)
        with pytest.raises(ValidationError, match="max_bytes"):
            validate_max_bytes(2_000_000)

    def test_truncate_text_and_metadata_builder(self) -> None:
        assert truncate_text(12345, 5) == (12345, False)
        assert truncate_text("hello", 10) == ("hello", False)
        assert truncate_text("hello world", 8) == ("hello...", True)
        assert truncate_text("abcdef", 3) == ("abc", True)
        assert truncate_text("hello", None) == ("hello", False)

        assert estimate_json_bytes(["a", 1, True]) > 0
        meta = build_pagination_metadata(
            offset=10,
            limit=5,
            returned=5,
            total=20,
            has_more=True,
            truncated=True,
            next_offset=15,
            next_cursor="A16",
        )
        assert meta == {
            "offset": 10,
            "limit": 5,
            "returned": 5,
            "total": 20,
            "has_more": True,
            "truncated": True,
            "next_offset": 15,
            "next_cursor": "A16",
        }


class TestReadDataPagination:
    """Pagination, preview metadata, byte budget, and cell truncation for read_data."""

    def test_500_row_sheet_default_and_preview_report_truncation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        wb_path = _create_sales_workbook(tmp_path / "sales_500.xlsx", num_rows=500)

        default_res = read_data_from_excel(str(wb_path), "Sales")
        assert default_res["status"] == "success"
        assert default_res["rows_returned"] == 100
        assert default_res["total_rows"] == 500
        assert default_res["has_more"] is True
        assert default_res["truncated"] is True
        assert default_res["next_offset"] == 100
        assert default_res["next_start_cell"] == "A101"
        assert default_res["pagination"]["has_more"] is True

        preview_res = read_data_from_excel(str(wb_path), "Sales", preview_only=True)
        assert preview_res["status"] == "success"
        assert preview_res["rows_returned"] == 100
        assert preview_res["total_rows"] == 500
        assert preview_res["has_more"] is True
        assert preview_res["truncated"] is True
        assert preview_res["next_start_cell"] == "A101"

        # Verify default paginated payload achieves >70% size reduction vs full 500 rows
        full_res = read_data_from_excel(
            str(wb_path), "Sales", limit=500, max_bytes=1_000_000
        )
        assert full_res["rows_returned"] == 500
        assert full_res["has_more"] is False
        default_size = len(json.dumps(default_res["data"]))
        full_size = len(json.dumps(full_res["data"]))
        assert default_size < full_size * 0.30

    def test_continue_with_next_start_cell_and_offset(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        wb_path = _create_sales_workbook(tmp_path / "sales_pages.xlsx", num_rows=50)

        collected: list[list[Any]] = []
        cursor: str | None = "A1"
        pages = 0
        while cursor is not None:
            res = read_data_from_excel(
                str(wb_path), "Sales", start_cell=cursor, limit=20
            )
            assert res["status"] == "success"
            collected.extend(res["data"])
            pages += 1
            cursor = res["next_start_cell"]

        assert pages == 3
        assert len(collected) == 50
        assert collected[0][0] == "RowID"
        assert collected[-1][0] == 49

        # Offset past end returns empty success page
        past_end = read_data_from_excel(str(wb_path), "Sales", offset=100, limit=10)
        assert past_end["status"] == "success"
        assert past_end["data"] == []
        assert past_end["has_more"] is False
        assert past_end["truncated"] is False

    def test_max_bytes_early_stop_and_cell_char_truncation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        wb_path = tmp_path / "long_cells.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Notes"
        ws.append(["ID", "Body"])
        for i in range(1, 21):
            ws.append([i, f"Row-{i:02d}-" + ("X" * 120)])
        wb.save(wb_path)
        wb.close()

        # Byte budget stops early and reports exact next_start_cell
        byte_res = read_data_from_excel(str(wb_path), "Notes", limit=20, max_bytes=350)
        assert byte_res["status"] == "success"
        assert 1 <= byte_res["rows_returned"] < 20
        assert byte_res["has_more"] is True
        assert byte_res["truncated"] is True
        assert byte_res["next_start_cell"] == f"A{byte_res['rows_returned'] + 1}"

        # Cell char truncation marks truncated=True even when all rows fit
        char_res = read_data_from_excel(
            str(wb_path), "Notes", limit=50, max_cell_chars=20
        )
        assert char_res["status"] == "success"
        assert char_res["has_more"] is False
        assert char_res["truncated"] is True
        assert str(char_res["data"][1][1]).endswith("...")
        assert len(str(char_res["data"][1][1])) == 20

        # Direct read_excel_range still returns plain list by default
        raw_rows = read_excel_range(wb_path, "Notes", "A1", "B5", max_cell_chars=15)
        assert isinstance(raw_rows, list)
        assert len(raw_rows) == 5
        assert str(raw_rows[1][1]).endswith("...")


class TestSearchAndProfilePagination:
    """Bounded search ceilings, offset pagination, and column-paginated profiling."""

    def test_find_cells_ceiling_offset_and_truncation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        wb_path = tmp_path / "search_paginated.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Items"
        for i in range(1, 13):
            ws.append([f"Item-{i:02d} " + ("Z" * 80)])
        wb.save(wb_path)
        wb.close()

        # Ceiling enforcement
        with pytest.raises(ValidationError, match="max_results"):
            find_cells_in_workbook(
                str(wb_path), query="Item", max_results=MAX_SEARCH_RESULTS + 1
            )

        err_res = find_cells(
            filename=str(wb_path), query="Item", max_results=MAX_SEARCH_RESULTS + 1
        )
        assert err_res["status"] == "error"

        # Paginate 12 matches in pages of 5
        p1 = find_cells(
            filename=str(wb_path),
            query="Item",
            max_results=5,
            offset=0,
            max_cell_chars=25,
        )
        assert p1["status"] == "success"
        d1 = p1["data"]
        assert d1["total_matches"] == 5
        assert d1["has_more"] is True
        assert d1["truncated"] is True
        assert d1["next_offset"] == 5
        assert d1["next_cursor"] == "5"
        assert d1["matches"][0]["value"].endswith("...")
        assert len(d1["matches"][0]["value"]) == 25

        p2 = find_cells(filename=str(wb_path), query="Item", max_results=5, offset=5)
        assert p2["data"]["total_matches"] == 5
        assert p2["data"]["has_more"] is True
        assert p2["data"]["next_offset"] == 10

        p3 = find_cells(filename=str(wb_path), query="Item", max_results=5, offset=10)
        assert p3["data"]["total_matches"] == 2
        assert p3["data"]["has_more"] is False
        assert p3["data"]["next_offset"] is None
        assert p3["data"]["next_cursor"] is None

    def test_profile_sheet_column_pagination_and_sample_truncation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        wb_path = tmp_path / "wide_profile.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Wide"
        ws.append([f"Col{i}" for i in range(1, 13)])
        ws.append([f"LongSampleValue-{i}-" + ("Q" * 60) for i in range(1, 13)])
        wb.save(wb_path)
        wb.close()

        p1 = profile_sheet(
            filename=str(wb_path),
            sheet_name="Wide",
            col_offset=0,
            col_limit=5,
            max_sample_chars=24,
        )
        assert p1["status"] == "success"
        d1 = p1["data"]
        assert d1["total_columns"] == 12
        assert len(d1["columns"]) == 5
        assert [c["column"] for c in d1["columns"]] == ["A", "B", "C", "D", "E"]
        assert d1["has_more"] is True
        assert d1["truncated"] is True
        assert d1["next_col_offset"] == 5
        assert d1["columns"][0]["samples"][0].endswith("...")
        assert len(d1["columns"][0]["samples"][0]) == 24

        p3 = profile_worksheet(
            str(wb_path), sheet_name="Wide", col_offset=10, col_limit=5
        )
        assert len(p3["columns"]) == 2
        assert [c["column"] for c in p3["columns"]] == ["K", "L"]
        assert p3["has_more"] is False
        assert p3["next_col_offset"] is None


class TestListOutlineAndMetadataPagination:
    """Pagination for list_excel_documents, get_workbook_outline, and get_workbook_metadata."""

    def test_list_excel_documents_pattern_and_pagination(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        for i in range(1, 7):
            (tmp_path / f"sales_{i:02d}.xlsx").write_bytes(b"placeholder")
            (tmp_path / f"budget_{i:02d}.xlsx").write_bytes(b"placeholder")

        # Glob pattern + pagination
        p1 = list_excel_documents(pattern="sales_*.xlsx", offset=0, limit=4)
        assert p1["status"] == "success"
        assert p1["count"] == 4
        assert p1["total_count"] == 6
        assert p1["has_more"] is True
        assert p1["truncated"] is True
        assert p1["next_offset"] == 4

        p2 = list_excel_documents(pattern="sales_*.xlsx", offset=4, limit=4)
        assert p2["status"] == "success"
        assert p2["count"] == 2
        assert p2["total_count"] == 6
        assert p2["has_more"] is False
        assert p2["truncated"] is False
        assert p2["next_offset"] is None

        # Substring pattern
        sub = list_excel_files_in_directory(pattern="budget", offset=0, limit=3)
        assert len(sub) == 3
        assert all("budget" in item["filename"] for item in sub)

    def test_outline_and_metadata_sheet_pagination(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        wb_path = tmp_path / "many_sheets.xlsx"
        wb = openpyxl.Workbook()
        ws0 = wb.active
        assert ws0 is not None
        ws0.title = "Tab1"
        ws0.append(["A", "B"])
        ws0.append([1, 2])
        for idx in range(2, 8):
            ws = wb.create_sheet(title=f"Tab{idx}")
            ws.append(["Col1", "Col2"])
            ws.append([idx, idx * 10])
        wb.save(wb_path)
        wb.close()

        # Outline pagination
        o1 = get_workbook_outline(str(wb_path), sheet_offset=0, sheet_limit=3)
        assert o1["status"] == "success"
        assert o1["data"]["total_sheets"] == 7
        assert len(o1["data"]["sheets"]) == 3
        assert [s["name"] for s in o1["data"]["sheets"]] == ["Tab1", "Tab2", "Tab3"]
        assert o1["data"]["has_more"] is True
        assert o1["data"]["truncated"] is True
        assert o1["data"]["next_sheet_offset"] == 3

        o_last = inspect_workbook_outline(str(wb_path), sheet_offset=6, sheet_limit=3)
        assert [s.name for s in o_last.sheets] == ["Tab7"]
        assert o_last.total_sheets == 7
        assert o_last.has_more is False
        assert o_last.truncated is False
        assert o_last.next_sheet_offset is None

        # Metadata pagination
        m1 = get_workbook_metadata(
            str(wb_path), include_ranges=True, sheet_offset=0, sheet_limit=3
        )
        assert m1["status"] == "success"
        assert m1["total_sheets"] == 7
        assert m1["sheets"] == ["Tab1", "Tab2", "Tab3"]
        assert set(m1["used_ranges"].keys()) == {"Tab1", "Tab2", "Tab3"}
        assert m1["has_more"] is True
        assert m1["next_sheet_offset"] == 3

        m_last = get_workbook_info(
            str(wb_path), include_ranges=True, sheet_offset=6, sheet_limit=3
        )
        assert m_last["sheets"] == ["Tab7"]
        assert m_last["total_sheets"] == 7
        assert m_last["has_more"] is False
        assert m_last["next_sheet_offset"] is None


def test_compound_mode_accepts_all_pagination_parameters(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify compound dispatchers forward all new pagination parameters cleanly."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    wb_path = _create_sales_workbook(tmp_path / "compound_sales.xlsx", num_rows=30)

    r_list = excel_workbook(
        "list", params={"pattern": "compound*", "offset": 0, "limit": 5}
    )
    assert r_list["status"] == "success"
    assert r_list["total_count"] == 1
    assert r_list["has_more"] is False

    r_meta = excel_workbook(
        "metadata",
        str(wb_path),
        {"include_ranges": True, "sheet_offset": 0, "sheet_limit": 10},
    )
    assert r_meta["status"] == "success"
    assert r_meta["total_sheets"] == 1
    assert r_meta["has_more"] is False

    r_read = excel_data(
        "read",
        str(wb_path),
        {
            "sheet_name": "Sales",
            "offset": 0,
            "limit": 10,
            "max_cell_chars": 30,
            "max_bytes": 4096,
        },
    )
    assert r_read["status"] == "success"
    assert r_read["rows_returned"] == 10
    assert r_read["has_more"] is True

    r_find = excel_data(
        "find_cells",
        str(wb_path),
        {"query": "Item-", "max_results": 5, "offset": 2, "max_cell_chars": 20},
    )
    assert r_find["status"] == "success"
    assert r_find["data"]["total_matches"] == 5
    assert r_find["data"]["has_more"] is True

    r_prof = excel_data(
        "profile_sheet",
        str(wb_path),
        {
            "sheet_name": "Sales",
            "col_offset": 1,
            "col_limit": 2,
            "max_sample_chars": 20,
        },
    )
    assert r_prof["status"] == "success"
    assert len(r_prof["data"]["columns"]) == 2
    assert r_prof["data"]["has_more"] is True
