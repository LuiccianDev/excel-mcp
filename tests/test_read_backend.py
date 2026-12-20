"""Tests for optional python-calamine read backend parity and streaming read limits."""

from __future__ import annotations

import datetime
from pathlib import Path
import zipfile

import openpyxl
import pytest

from excel_mcp.core import _io_archive
from excel_mcp.core._io import workbook_session
from excel_mcp.core._read_backend import (
    active_read_backend,
    is_calamine_available,
)
from excel_mcp.core.data import read_excel_range, read_excel_range_structured
from excel_mcp.core.search import find_cells_in_workbook, profile_worksheet
from excel_mcp.exceptions import ValidationError


def _create_offset_mixed_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws["B2"] = "ID"
    ws["C2"] = "Amount"
    ws["D2"] = "Flag"
    ws["E2"] = "Date"
    ws["F2"] = "Timestamp"
    ws["B3"] = 101
    ws["C3"] = 12.5
    ws["D3"] = True
    ws["E3"] = datetime.date(2026, 3, 14)
    ws["F3"] = datetime.datetime(2026, 3, 14, 9, 30, 0)
    ws["B4"] = 102
    ws["C4"] = 200
    ws["D4"] = False
    ws["E4"] = None
    ws["F4"] = "note"
    wb.create_sheet("Empty")
    wb.save(path)


def test_backend_resolution_and_validation(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("EXCEL_MCP_READ_BACKEND", "openpyxl")
    assert active_read_backend(include_formulas=False) == "openpyxl"

    monkeypatch.setenv("EXCEL_MCP_READ_BACKEND", "auto")
    assert active_read_backend(include_formulas=True) == "openpyxl"
    if is_calamine_available():
        assert active_read_backend(include_formulas=False) == "calamine"
    else:
        assert active_read_backend(include_formulas=False) == "openpyxl"

    monkeypatch.setenv("EXCEL_MCP_READ_BACKEND", "invalid_engine")
    with pytest.raises(ValidationError, match="EXCEL_MCP_READ_BACKEND"):
        active_read_backend()


@pytest.mark.skipif(not is_calamine_available(), reason="python-calamine not installed")
def test_calamine_matches_openpyxl_on_offset_mixed_types_and_empty_sheet(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    wb_path = tmp_path / "offset_mixed.xlsx"
    _create_offset_mixed_workbook(wb_path)

    monkeypatch.setenv("EXCEL_MCP_READ_BACKEND", "openpyxl")
    py_range = read_excel_range(wb_path, "Data", "B2", "F4", return_metadata=True)
    py_struct = read_excel_range_structured(wb_path, "Data", "B2", "F4")
    py_empty = read_excel_range(wb_path, "Empty", "A1", return_metadata=True)
    py_profile = profile_worksheet(str(wb_path), "Data", header_row=2)
    py_find = find_cells_in_workbook(str(wb_path), "note", search_values=True)

    monkeypatch.setenv("EXCEL_MCP_READ_BACKEND", "calamine")
    rs_range = read_excel_range(wb_path, "Data", "B2", "F4", return_metadata=True)
    rs_struct = read_excel_range_structured(wb_path, "Data", "B2", "F4")
    rs_empty = read_excel_range(wb_path, "Empty", "A1", return_metadata=True)
    rs_profile = profile_worksheet(str(wb_path), "Data", header_row=2)
    rs_find = find_cells_in_workbook(str(wb_path), "note", search_values=True)

    assert rs_range.data == py_range.data
    assert rs_range.total_rows == py_range.total_rows
    assert rs_range.rows_returned == py_range.rows_returned
    assert rs_struct == py_struct
    assert rs_empty.data == py_empty.data
    assert rs_profile == py_profile
    assert rs_find == py_find


def test_streaming_read_allows_rows_above_strict_dom_cap_and_isolates_cache(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    wb_path = tmp_path / "above_strict_cap.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Rows"
    for r in range(1, 12):
        ws.cell(row=r, column=1, value=f"row_{r}")
    wb.save(wb_path)

    # Lower strict DOM cap below 11 rows while streaming read stays unlocked
    monkeypatch.setattr(_io_archive, "MAX_XLSX_ROWS", 5)
    monkeypatch.setenv("EXCEL_MCP_MAX_READ_ROWS", "50")

    with workbook_session(wb_path, mode="read", streaming_read=True) as read_wb:
        assert read_wb["Rows"].max_row == 11

    # Strict edit mode MUST NOT reuse the streaming-read validation cache entry
    with pytest.raises(ValidationError, match="<row> element limit"):
        with workbook_session(wb_path, mode="edit", save=False):
            pass


def test_streaming_read_env_validation(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    wb_path = tmp_path / "env_check.xlsx"
    wb = openpyxl.Workbook()
    wb.save(wb_path)

    monkeypatch.setenv("EXCEL_MCP_MAX_READ_ROWS", "not-a-number")
    with pytest.raises(ValidationError, match="EXCEL_MCP_MAX_READ_ROWS"):
        with workbook_session(wb_path, mode="read", streaming_read=True):
            pass

    monkeypatch.setenv("EXCEL_MCP_MAX_READ_ROWS", "9999999")
    with pytest.raises(ValidationError, match="EXCEL_MCP_MAX_READ_ROWS"):
        with workbook_session(wb_path, mode="read", streaming_read=True):
            pass


def test_streaming_read_still_rejects_corrupt_zip(tmp_path: Path) -> None:
    bad = tmp_path / "bad.xlsx"
    with zipfile.ZipFile(bad, "w") as zf:
        zf.writestr("not_excel.txt", "hello")
    with pytest.raises(Exception):
        with workbook_session(bad, mode="read", streaming_read=True):
            pass


def test_rust_fast_worksheet_scan_blocks_doctype_across_chunk_boundary(
    tmp_path: Path,
) -> None:
    from excel_mcp.core._io_archive import _ZIP_READ_CHUNK_SIZE, _validate_xlsx_archive

    evil = tmp_path / "evil_dtd.xlsx"
    wb = openpyxl.Workbook()
    wb.save(evil)
    patched = tmp_path / "evil_dtd_patched.xlsx"
    pad_len = _ZIP_READ_CHUNK_SIZE - 4
    payload = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        + b" " * pad_len
        + b"<!DOCTYPE x [<!ENTITY y 'z'>]><worksheet/>"
    )
    with zipfile.ZipFile(evil, "r") as zin, zipfile.ZipFile(patched, "w") as zout:
        for info in zin.infolist():
            data = (
                payload
                if info.filename == "xl/worksheets/sheet1.xml"
                else zin.read(info.filename)
            )
            zout.writestr(info, data)

    with pytest.raises(ValidationError, match="forbidden XML construct"):
        _validate_xlsx_archive(
            patched,
            patched.name,
            streaming_read=True,
            rust_fast_worksheet_scan=True,
        )
