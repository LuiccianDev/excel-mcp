"""Tests for streaming XML archive validation and bounded stat-keyed cache."""

from __future__ import annotations

import json
import os
from pathlib import Path
import tracemalloc
import zipfile

import openpyxl
import pytest

from excel_mcp.core import _io as io_module
from excel_mcp.core._io import atomic_save, workbook_session
from excel_mcp.exceptions import ValidationError
from excel_mcp.utils.metrics import track_tool_metrics


def _make_workbook(path: Path, cell_value: str = "hello") -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = cell_value
    wb.save(path)
    wb.close()
    return path


def _make_xml_zip(
    path: Path,
    members: dict[str, bytes],
    *,
    compression: int = zipfile.ZIP_DEFLATED,
) -> Path:
    with zipfile.ZipFile(path, "w", compression=compression) as zf:
        for name, payload in members.items():
            zf.writestr(name, payload)
    return path


def test_chunk_boundary_splits_detect_merge_and_hyperlink_without_double_count(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(io_module, "_XML_SCAN_CHUNK_BYTES", 32)
    monkeypatch.setattr(io_module, "MAX_XLSX_MERGE_CELLS", 3)
    monkeypatch.setattr(io_module, "MAX_XLSX_HYPERLINKS", 3)

    merge_tag = b'<mergeCell ref="A1:XFD1048576"/>'
    for pad in range(1, 35):
        target = tmp_path / f"split_merge_area_{pad}.xlsx"
        xml = b"<worksheet>" + (b"x" * pad) + merge_tag + b"</worksheet>"
        _make_xml_zip(target, {"xl/worksheets/sheet1.xml": xml})
        with pytest.raises(ValidationError, match="mergeCell area limit"):
            io_module._validate_xlsx_archive(target)

    hyperlink_tag = b'<hyperlink ref="A1:XFD1048576" r:id="rId1"/>'
    for pad in range(1, 35):
        target = tmp_path / f"split_hyperlink_area_{pad}.xlsx"
        xml = b"<worksheet>" + (b"y" * pad) + hyperlink_tag + b"</worksheet>"
        _make_xml_zip(target, {"xl/worksheets/sheet1.xml": xml})
        with pytest.raises(ValidationError, match="hyperlink area limit"):
            io_module._validate_xlsx_archive(target)

    # Exact limit split across chunk boundaries must NOT double-count and must pass.
    exact_target = tmp_path / "exact_split_counts.xlsx"
    exact_xml = (
        b"<worksheet>"
        + (b"a" * 20)
        + b'<mergeCell ref="A1:B1"/>'
        + (b"b" * 17)
        + b'<mergeCell ref="A2:B2"/>'
        + (b"c" * 23)
        + b'<mergeCell ref="A3:B3"/>'
        + (b"d" * 19)
        + b'<hyperlink ref="C1" r:id="rId1"/>'
        + (b"e" * 13)
        + b'<hyperlink ref="C2" r:id="rId2"/>'
        + (b"f" * 29)
        + b'<hyperlink ref="C3" r:id="rId3"/>'
        + b"</worksheet>"
    )
    _make_xml_zip(exact_target, {"xl/worksheets/sheet1.xml": exact_xml})
    io_module._validate_xlsx_archive(exact_target)

    # Adding one more mergeCell or hyperlink must trip the count limit.
    over_merge = tmp_path / "over_merge_count.xlsx"
    _make_xml_zip(
        over_merge,
        {
            "xl/worksheets/sheet1.xml": exact_xml.replace(
                b"</worksheet>", b'<mergeCell ref="A4:B4"/></worksheet>'
            )
        },
    )
    with pytest.raises(ValidationError, match="mergeCell limit"):
        io_module._validate_xlsx_archive(over_merge)

    over_link = tmp_path / "over_link_count.xlsx"
    _make_xml_zip(
        over_link,
        {
            "xl/worksheets/sheet1.xml": exact_xml.replace(
                b"</worksheet>", b'<hyperlink ref="C4" r:id="rId4"/></worksheet>'
            )
        },
    )
    with pytest.raises(ValidationError, match="hyperlink limit"):
        io_module._validate_xlsx_archive(over_link)


def test_unclosed_tag_carry_over_is_bounded_and_resumes_scanning(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(io_module, "_XML_SCAN_CHUNK_BYTES", 16 * 1024)
    monkeypatch.setattr(io_module, "_XML_TAG_CARRY_MAX_BYTES", 4 * 1024)

    # 2 MiB of unclosed '<' tag content (stored uncompressed to stay under ratio limit).
    unclosed_payload = b"<unclosed " + (b"z" * (2 * 1024 * 1024))
    target = tmp_path / "unclosed_tag.xlsx"
    _make_xml_zip(
        target,
        {"xl/worksheets/sheet1.xml": unclosed_payload},
        compression=zipfile.ZIP_STORED,
    )

    tracemalloc.start()
    try:
        io_module._validate_xlsx_archive(target)
        _, peak_bytes = tracemalloc.get_traced_memory()
    finally:
        tracemalloc.stop()

    # Peak memory must remain far smaller than the 2 MiB payload.
    assert peak_bytes < 512 * 1024

    # After dropping an oversized unclosed tag, subsequent valid tags must still be caught.
    target_with_tail_bomb = tmp_path / "unclosed_then_merge.xlsx"
    _make_xml_zip(
        target_with_tail_bomb,
        {
            "xl/worksheets/sheet1.xml": (
                b"<unclosed "
                + (b"z" * (64 * 1024))
                + b'<mergeCell ref="A1:XFD1048576"/>'
            )
        },
        compression=zipfile.ZIP_STORED,
    )
    with pytest.raises(ValidationError, match="mergeCell area limit"):
        io_module._validate_xlsx_archive(target_with_tail_bomb)


def test_streaming_validation_keeps_peak_memory_bounded_for_large_members(
    tmp_path: Path,
) -> None:
    # >3 MiB metadata XML + >3 MiB worksheet XML stored uncompressed.
    meta_xml = b"<sst>" + (b"<si><t>abcdefghij</t></si>" * 130_000) + b"</sst>"
    sheet_xml = (
        b"<worksheet><sheetData>"
        + (b"<row><c><v>1234567890</v></c></row>" * 110_000)
        + b"</sheetData></worksheet>"
    )
    assert len(meta_xml) > 3 * 1024 * 1024
    assert len(sheet_xml) > 3 * 1024 * 1024

    target = tmp_path / "large_streaming.xlsx"
    _make_xml_zip(
        target,
        {
            "xl/sharedStrings.xml": meta_xml,
            "xl/worksheets/sheet1.xml": sheet_xml,
        },
        compression=zipfile.ZIP_STORED,
    )

    tracemalloc.start()
    try:
        io_module._validate_xlsx_archive(target)
        _, peak_bytes = tracemalloc.get_traced_memory()
    finally:
        tracemalloc.stop()

    # Must not allocate a full-member (~3 MiB) buffer.
    assert peak_bytes < 1024 * 1024


def test_validation_cache_hits_on_repeated_reads_and_invalidates_on_modifications(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    target = _make_workbook(tmp_path / "cached.xlsx", "v1")
    io_module._invalidate_validation_cache(target)

    scan_calls = 0
    original_validate_bounds = io_module._validate_worksheet_xml_bounds

    def counting_validate_bounds(
        zf: zipfile.ZipFile,
        infos: list[zipfile.ZipInfo],
        archive_name: str,
        *,
        archive_file_size: int,
        total_compressed: int,
    ) -> None:
        nonlocal scan_calls
        scan_calls += 1
        original_validate_bounds(
            zf,
            infos,
            archive_name,
            archive_file_size=archive_file_size,
            total_compressed=total_compressed,
        )

    monkeypatch.setattr(
        io_module, "_validate_worksheet_xml_bounds", counting_validate_bounds
    )

    # First read validates and caches.
    with workbook_session(target, mode="read") as wb:
        assert wb["Sheet1"]["A1"].value == "v1"
    assert scan_calls == 1

    # Repeated reads on unchanged file hit cache and skip re-validation.
    with workbook_session(target, mode="read") as wb:
        assert wb["Sheet1"]["A1"].value == "v1"
    with workbook_session(target, mode="read") as wb:
        assert wb["Sheet1"]["A1"].value == "v1"
    assert scan_calls == 1

    # Modifying via atomic_save evicts cache and forces re-validation on next read.
    wb_new = openpyxl.Workbook()
    ws_new = wb_new.active
    assert ws_new is not None
    ws_new.title = "Sheet1"
    ws_new["A1"] = "v2_atomic_save"
    atomic_save(wb_new, target)
    wb_new.close()

    with workbook_session(target, mode="read") as wb:
        assert wb["Sheet1"]["A1"].value == "v2_atomic_save"
    assert scan_calls == 2

    # Modifying in-place externally invalidates cache key and re-validates.
    with zipfile.ZipFile(target, "r") as zin:
        items = [(info.filename, zin.read(info.filename)) for info in zin.infolist()]
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in items:
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(
                    b"</worksheet>",
                    b'<mergeCells count="1"><mergeCell ref="A1:XFD1048576"/></mergeCells></worksheet>',
                )
            zout.writestr(name, data)
    # Bump mtime explicitly to guard against coarse filesystem timestamp ticks.
    st = target.stat()
    os.utime(target, ns=(st.st_atime_ns, st.st_mtime_ns + 1_000_000_000))

    with pytest.raises(ValidationError, match="mergeCell area limit"):
        with workbook_session(target, mode="read"):
            pass
    assert scan_calls == 3


def test_validation_cache_lru_bound_and_never_caches_failures_or_non_zips(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(io_module, "_VALIDATION_CACHE_MAX_ENTRIES", 3)
    with io_module._validation_cache_lock:
        io_module._validation_cache.clear()

    # Non-ZIP file must not be cached.
    plain_file = tmp_path / "not_a_zip.xlsx"
    plain_file.write_text("plain text", encoding="utf-8")
    io_module._validate_xlsx_archive(plain_file)
    with io_module._validation_cache_lock:
        assert len(io_module._validation_cache) == 0

    # Failed validation must not be cached.
    bad_zip = _make_xml_zip(
        tmp_path / "bad.xlsx",
        {
            "xl/worksheets/sheet1.xml": (
                b'<worksheet><mergeCell ref="A1:XFD1048576"/></worksheet>'
            )
        },
    )
    for _ in range(2):
        with pytest.raises(ValidationError, match="mergeCell area limit"):
            io_module._validate_xlsx_archive(bad_zip)
    with io_module._validation_cache_lock:
        assert len(io_module._validation_cache) == 0

    # Validating more files than max capacity evicts LRU entries.
    files = [_make_workbook(tmp_path / f"wb_{i}.xlsx", f"v{i}") for i in range(5)]
    for path in files:
        io_module._validate_xlsx_archive(path)

    with io_module._validation_cache_lock:
        assert len(io_module._validation_cache) == 3
        cached_paths = {key[0] for key in io_module._validation_cache}
    assert str(files[0].resolve()) not in cached_paths
    assert str(files[1].resolve()) not in cached_paths
    assert str(files[2].resolve()) in cached_paths
    assert str(files[3].resolve()) in cached_paths
    assert str(files[4].resolve()) in cached_paths


def test_spoofed_zipinfo_file_size_fails_fast_during_streaming(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import copy

    real_infolist = zipfile.ZipFile.infolist
    real_open = zipfile.ZipFile.open

    def spoofed_infolist(self: zipfile.ZipFile) -> list[zipfile.ZipInfo]:
        spoofed: list[zipfile.ZipInfo] = []
        for info in real_infolist(self):
            cloned = copy.copy(info)
            cloned.file_size = 10
            spoofed.append(cloned)
        return spoofed

    def open_real_stream(
        self: zipfile.ZipFile,
        name: str | zipfile.ZipInfo,
        mode: str = "r",
        pwd: bytes | None = None,
        *,
        force_zip64: bool = False,
    ) -> object:
        member_name = name.filename if isinstance(name, zipfile.ZipInfo) else name
        return real_open(self, member_name, mode=mode, pwd=pwd, force_zip64=force_zip64)

    monkeypatch.setattr(zipfile.ZipFile, "infolist", spoofed_infolist)
    monkeypatch.setattr(zipfile.ZipFile, "open", open_real_stream)

    # Case 1: Spoofed ZipInfo.file_size hiding a worksheet exceeding MAX_WORKSHEET_XML_BYTES.
    monkeypatch.setattr(io_module, "MAX_WORKSHEET_XML_BYTES", 200 * 1024)
    oversized_sheet = _make_xml_zip(
        tmp_path / "spoofed_size.xlsx",
        {"xl/worksheets/sheet1.xml": b"<w>" + os.urandom(300 * 1024) + b"</w>"},
        compression=zipfile.ZIP_DEFLATED,
    )
    with pytest.raises(ValidationError, match="decompressed byte limit"):
        io_module._validate_xlsx_archive(oversized_sheet)

    # Case 2: Spoofed ZipInfo.file_size hiding a high compression ratio member.
    monkeypatch.setattr(io_module, "MAX_WORKSHEET_XML_BYTES", 50 * 1024 * 1024)
    ratio_bomb = _make_xml_zip(
        tmp_path / "spoofed_ratio.xlsx",
        {"xl/sharedStrings.xml": b"A" * (2 * 1024 * 1024)},
        compression=zipfile.ZIP_DEFLATED,
    )
    with pytest.raises(ValidationError, match="compression ratio limit"):
        io_module._validate_xlsx_archive(ratio_bomb)

    # Case 3: Spoofed ZipInfo.file_size hiding an aggregate compression ratio bomb.
    agg_bomb = _make_xml_zip(
        tmp_path / "spoofed_agg_ratio.xlsx",
        {
            "xl/part1.xml": b"A" * (600 * 1024),
            "xl/part2.xml": b"A" * (600 * 1024),
        },
        compression=zipfile.ZIP_DEFLATED,
    )
    with pytest.raises(ValidationError, match="aggregate compression ratio"):
        io_module._validate_xlsx_archive(agg_bomb)


def test_workbook_session_records_io_validate_phase_metric(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    metrics_file = tmp_path / "validate_metrics.jsonl"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))
    target = _make_workbook(tmp_path / "metrics_sample.xlsx", "ok")
    io_module._invalidate_validation_cache(target)

    with track_tool_metrics("test_read_tool", action="read"):
        with workbook_session(target, mode="read") as wb:
            assert wb["Sheet1"]["A1"].value == "ok"

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) == 1
    assert "io_validate_ms" in records[0]["phases"]
    assert "io_read_ms" in records[0]["phases"]
