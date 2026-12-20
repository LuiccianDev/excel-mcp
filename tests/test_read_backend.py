"""Tests for optional python-calamine read backend parity and streaming read limits."""

from __future__ import annotations

import datetime
from pathlib import Path
import sys
import types
import zipfile

import openpyxl
import pytest

from excel_mcp.core import _io_archive, _read_backend as read_backend
from excel_mcp.core._io import workbook_session
from excel_mcp.core._read_backend import (
    CalamineSheetAdapter,
    CalamineWorkbookAdapter,
    _read_cache,
    active_read_backend,
    clear_read_cache,
    invalidate_read_cache,
    is_calamine_available,
    open_calamine_workbook,
)
from excel_mcp.core.data import (
    read_excel_range,
    read_excel_range_structured,
    write_data,
)
from excel_mcp.core.search import find_cells_in_workbook, profile_worksheet
from excel_mcp.exceptions import SheetNotFoundError, ValidationError, WorkbookError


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


@pytest.mark.skipif(not is_calamine_available(), reason="python-calamine not installed")
def test_calamine_handles_inflated_and_missing_erp_dimension_tags(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    src = tmp_path / "base.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "ERP"
    ws["A1"] = "Header"
    ws["B2"] = 42
    wb.save(src)

    inflated = tmp_path / "inflated_dim.xlsx"
    missing_dim = tmp_path / "missing_dim.xlsx"
    with zipfile.ZipFile(src, "r") as zin:
        items = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    sheet_xml = items["xl/worksheets/sheet1.xml"]
    assert b'<dimension ref="A1:B2" />' in sheet_xml

    for target_path, replacement in (
        (inflated, b'<dimension ref="A1:Z1048576" />'),
        (missing_dim, b""),
    ):
        with zipfile.ZipFile(target_path, "w") as zout:
            for name, payload in items.items():
                if name == "xl/worksheets/sheet1.xml":
                    payload = payload.replace(b'<dimension ref="A1:B2" />', replacement)
                zout.writestr(name, payload)

    monkeypatch.setenv("EXCEL_MCP_READ_BACKEND", "calamine")
    for candidate in (inflated, missing_dim):
        res = read_excel_range(candidate, "ERP", "A1", limit=10, return_metadata=True)
        assert res.data == [["Header", None], [None, 42]]
        assert res.total_rows == 2


def test_streaming_read_allows_high_compression_ratio_while_strict_rejects(
    tmp_path: Path,
) -> None:
    # Build a repetitive >1.2 MiB worksheet that compresses ~150:1 (>100 strict, <250 streaming)
    src = tmp_path / "base.xlsx"
    wb = openpyxl.Workbook()
    wb.save(src)
    high_ratio = tmp_path / "repetitive_ratio.xlsx"
    repeated_rows = b"<row><c><v>0</v></c></row>" * 46_000
    varying_tail = b"".join(
        f'<row r="{46_001 + i}"><c r="A{46_001 + i}"><v>{(i * 7919) % 104729}</v></c></row>'.encode(
            "ascii"
        )
        for i in range(450)
    )
    sheet_payload = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b"<sheetData>" + repeated_rows + varying_tail + b"</sheetData></worksheet>"
    )
    with (
        zipfile.ZipFile(src, "r") as zin,
        zipfile.ZipFile(
            high_ratio, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
        ) as zout,
    ):
        for info in zin.infolist():
            if info.filename == "xl/worksheets/sheet1.xml":
                zout.writestr("xl/worksheets/sheet1.xml", sheet_payload)
            else:
                zout.writestr(info, zin.read(info.filename))

    # Strict edit mode enforces 100.0 ratio cap
    with pytest.raises(ValidationError, match="compression ratio limit"):
        _io_archive._validate_xlsx_archive(
            high_ratio, high_ratio.name, streaming_read=False
        )

    # Streaming read allows legitimate 250:1 corporate tables
    _io_archive._validate_xlsx_archive(
        high_ratio,
        high_ratio.name,
        streaming_read=True,
        rust_fast_worksheet_scan=True,
    )


@pytest.mark.skipif(not is_calamine_available(), reason="python-calamine not installed")
def test_calamine_session_cache_reuses_and_invalidates_on_save(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    clear_read_cache()
    monkeypatch.setenv("EXCEL_MCP_READ_BACKEND", "calamine")
    monkeypatch.setenv("EXCEL_MCP_READ_CACHE_TTL", "120")

    wb_path = tmp_path / "cached.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws["A1"] = "v1"
    wb.save(wb_path)

    # Turn 1 populates LRU cache with 1 workbook entry and 1 cached sheet
    first = read_excel_range(wb_path, "Data", "A1", return_metadata=True)
    assert first.data == [["v1"]]
    assert len(_read_cache) == 1
    cached_entry = next(iter(_read_cache.values()))
    assert "Data" in cached_entry.adapter._sheet_cache

    # Turn 2 reuses the exact cached workbook and sheet object
    second = read_excel_range(wb_path, "Data", "A1", return_metadata=True)
    assert second.data == [["v1"]]
    assert next(iter(_read_cache.values())) is cached_entry

    # Atomic write must succeed without file-lock PermissionError on Windows and evict cache
    write_data(wb_path, "Data", [["v2"]], start_cell="A1")
    assert len(_read_cache) == 0

    third = read_excel_range(wb_path, "Data", "A1", return_metadata=True)
    assert third.data == [["v2"]]
    clear_read_cache()


def test_streaming_read_limits_default_to_64m_cells_and_250_ratio() -> None:
    from excel_mcp.core._io_archive_limits import resolve_archive_limits

    limits = resolve_archive_limits(
        streaming_read=True,
        default_max_rows=250_000,
        default_max_cells=1_000_000,
        default_max_worksheet_xml_bytes=50 * 1024 * 1024,
        default_max_uncompressed_bytes=250 * 1024 * 1024,
        default_max_shared_strings=500_000,
        default_max_compression_ratio=100.0,
    )
    assert limits.max_rows == 1_048_576
    assert limits.max_cells == 64_000_000
    assert limits.max_compression_ratio == 250.0


class _StubCalamineSheet:
    def __init__(
        self,
        rows: list[list[object]],
        *,
        start: tuple[int, int] | None = (0, 0),
        end: tuple[int, int] | None = None,
    ) -> None:
        self._rows = rows
        self.start = start
        self.end = end

    def iter_rows(self) -> list[list[object]]:
        return self._rows


class _StubCalamineWorkbook:
    def __init__(self, sheets: dict[str, _StubCalamineSheet]) -> None:
        self._sheets = sheets
        self.sheet_names = list(sheets.keys())
        self.closed = False

    def get_sheet_by_name(self, name: str) -> _StubCalamineSheet:
        return self._sheets[name]

    def close(self) -> None:
        self.closed = True


def _install_stub_calamine(
    monkeypatch: pytest.MonkeyPatch,
    factory: object,
) -> tuple[type[Exception], type[Exception], type[Exception]]:
    class _FakeCalamineError(Exception):
        pass

    class _FakeZipError(Exception):
        pass

    class _FakeXmlError(Exception):
        pass

    fake_mod = types.ModuleType("python_calamine")
    fake_cls = type(
        "CalamineWorkbook",
        (),
        {"from_filelike": staticmethod(factory)},
    )
    fake_mod.CalamineWorkbook = fake_cls  # type: ignore[attr-defined]
    fake_mod.CalamineError = _FakeCalamineError  # type: ignore[attr-defined]
    fake_mod.ZipError = _FakeZipError  # type: ignore[attr-defined]
    fake_mod.XmlError = _FakeXmlError  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "python_calamine", fake_mod)
    monkeypatch.setattr(read_backend, "is_calamine_available", lambda: True)
    return _FakeCalamineError, _FakeZipError, _FakeXmlError


def test_stub_adapter_types_offsets_empty_and_errors() -> None:
    empty_sheet = _StubCalamineSheet([], start=None, end=None)
    data_sheet = _StubCalamineSheet(
        [
            ["", ""],
            ["hdr", 42.0],
            [datetime.date(2026, 5, 1), 3.25],
        ],
        start=(1, 1),
        end=(2, 2),
    )
    stub_wb = _StubCalamineWorkbook({"Data": data_sheet, "Empty": empty_sheet})
    adapter = CalamineWorkbookAdapter(stub_wb)

    assert adapter.active is not None
    assert adapter.active.title == "Data"
    assert [s.title for s in adapter.worksheets] == ["Data", "Empty"]
    with pytest.raises(SheetNotFoundError):
        _ = adapter["Missing"]

    empty_adapter = adapter["Empty"]
    assert empty_adapter.max_row == 1
    assert empty_adapter.max_column == 1
    assert list(empty_adapter.iter_rows()) == []

    data_adapter = adapter["Data"]
    assert data_adapter.dimensions == "B2:C3"
    rows = list(data_adapter.iter_rows(min_row=1, max_row=3, min_col=1, max_col=3))
    assert rows == [
        (None, None, None),
        (None, "hdr", 42),
        (None, datetime.datetime(2026, 5, 1, 0, 0), 3.25),
    ]
    assert list(data_adapter.iter_rows(min_row=10, max_row=12)) == []
    with pytest.raises(NotImplementedError):
        list(data_adapter.iter_rows(values_only=False))

    adapter.close()
    assert stub_wb.closed is True
    assert CalamineWorkbookAdapter(_StubCalamineWorkbook({})).active is None


def test_stub_open_calamine_lru_budget_ttl_and_errors(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    clear_read_cache()
    wb_a = tmp_path / "a.xlsx"
    wb_b = tmp_path / "b.xlsx"
    for p in (wb_a, wb_b):
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "S1"
        ws["A1"] = p.stem
        wb.save(p)

    created: list[_StubCalamineWorkbook] = []

    def _make_wb(_stream: object) -> _StubCalamineWorkbook:
        inst = _StubCalamineWorkbook(
            {"S1": _StubCalamineSheet([["ok"]], start=(0, 0), end=(0, 0))}
        )
        created.append(inst)
        return inst

    _install_stub_calamine(monkeypatch, _make_wb)
    monkeypatch.setenv("EXCEL_MCP_READ_BACKEND", "calamine")

    # 1. Invalid TTL validation
    monkeypatch.setenv("EXCEL_MCP_READ_CACHE_TTL", "bad")
    with pytest.raises(ValidationError, match="EXCEL_MCP_READ_CACHE_TTL"):
        with open_calamine_workbook(wb_a):
            pass
    monkeypatch.setenv("EXCEL_MCP_READ_CACHE_TTL", "-5")
    with pytest.raises(ValidationError, match="EXCEL_MCP_READ_CACHE_TTL"):
        with open_calamine_workbook(wb_a):
            pass

    # 2. TTL=0 disables caching and closes immediately on exit
    monkeypatch.setenv("EXCEL_MCP_READ_CACHE_TTL", "0")
    with open_calamine_workbook(wb_a) as w1:
        assert w1.sheetnames == ["S1"]
    assert created[-1].closed is True
    assert len(_read_cache) == 0

    # 3. Total compressed-byte budget (64 MiB) preventively evicts A before loading B
    monkeypatch.setenv("EXCEL_MCP_READ_CACHE_TTL", "120")
    file_size = wb_a.stat().st_size
    monkeypatch.setattr(
        read_backend, "_READ_CACHE_MAX_TOTAL_COMPRESSED_BYTES", file_size + 1
    )
    monkeypatch.setattr(read_backend, "_READ_CACHE_MAX_COMPRESSED_BYTES", file_size * 4)
    with open_calamine_workbook(wb_a) as wa1:
        assert wa1["S1"].max_row == 1
    first_stub = created[-1]
    assert first_stub.closed is False
    assert len(_read_cache) == 1

    # Hit on A reuses first_stub without creating a new workbook
    count_before_hit = len(created)
    with open_calamine_workbook(wb_a):
        pass
    assert len(created) == count_before_hit

    # Loading B exceeds total byte budget -> A is closed BEFORE B is parsed
    evicted_before_parse: list[bool] = []

    def _make_wb_check_evicted(_stream: object) -> _StubCalamineWorkbook:
        evicted_before_parse.append(first_stub.closed)
        return _make_wb(_stream)

    _install_stub_calamine(monkeypatch, _make_wb_check_evicted)
    with open_calamine_workbook(wb_b):
        pass
    assert evicted_before_parse == [True]
    assert len(_read_cache) == 1

    # 4. TTL expiration evicts stale entry on next read
    cached_key = next(iter(_read_cache.keys()))
    _read_cache[cached_key].expires_at = 0.0
    with open_calamine_workbook(wb_b):
        pass
    assert len(_read_cache) == 1

    # 5. Invalidate + clear + missing calamine error + WorkbookError wrapping
    invalidate_read_cache(wb_b)
    assert len(_read_cache) == 0
    clear_read_cache()

    err_holder: list[type[Exception]] = []

    def _raise_err(_stream: object) -> _StubCalamineWorkbook:
        raise err_holder[0]("corrupt stream")

    err_cls, _, _ = _install_stub_calamine(monkeypatch, _raise_err)
    err_holder.append(err_cls)
    with pytest.raises(WorkbookError, match="Failed to load workbook"):
        with open_calamine_workbook(wb_a):
            pass

    monkeypatch.setattr(read_backend, "is_calamine_available", lambda: False)
    with pytest.raises(ValidationError, match="python-calamine"):
        active_read_backend()
    assert isinstance(
        CalamineSheetAdapter(_StubCalamineSheet([], start=None, end=None), "X"),
        CalamineSheetAdapter,
    )
