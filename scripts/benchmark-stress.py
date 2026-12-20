#!/usr/bin/env python3
"""Large-file stress benchmark with isolated-subprocess Peak RSS, sharedStrings, and multi-turn LRU cache.

Generates deterministic raw tabular .xlsx fixtures (default: 100,000 and 500,000 rows)
in a temporary directory and runs heavy scenarios in isolated child Python processes so OS
Peak Working Set / ru_maxrss reflects each test accurately without cross-scenario contamination.

Measures:
- Security validation breakdown (64 KiB CRC/ratio vs Rust-fast byte scan vs defusedxml SAX)
- 100k x 15 comparison: openpyxl vs python-calamine (Rust)
- 500k x 15 isolated Peak RSS comparison: inlineStr vs high-cardinality sharedStrings.xml
- 500k x 15 4-turn LLM session simulation (Turn 1 cold -> Turn 2 deep read -> Turn 3 profile -> Turn 4 find)
- Streaming dynamic summary table (create_pivot_table) at 1,000 and 10,000 rows

Usage:
    uv run --no-sync python -u scripts/benchmark-stress.py
    uv run --no-sync python -u scripts/benchmark-stress.py --rows 100000,500000
    uv run --no-sync python -u scripts/benchmark-stress.py --json-out stress.json
"""

from __future__ import annotations

import argparse
from collections.abc import Callable
import ctypes
from ctypes import wintypes
from dataclasses import asdict, dataclass
import gc
import importlib
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import tracemalloc
from typing import Any
import zipfile

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT / "src") not in sys.path:
    sys.path.insert(0, str(ROOT / "src"))

from excel_mcp.core._io_archive import (
    _stream_validate_xml_member,
    _stream_validate_zip_sizes,
    _validate_xlsx_archive,
    _validation_cache,
)
from excel_mcp.core._io_archive_limits import resolve_archive_limits
from excel_mcp.core._read_backend import clear_read_cache, is_calamine_available
from excel_mcp.core._search_outline import inspect_workbook_outline
from excel_mcp.core.data import read_excel_range
from excel_mcp.core.pivot import create_pivot_table
from excel_mcp.core.search import find_cells_in_workbook, profile_worksheet


class _ProcessMemoryCounters(ctypes.Structure):
    _fields_ = [
        ("cb", wintypes.DWORD),
        ("PageFaultCount", wintypes.DWORD),
        ("PeakWorkingSetSize", ctypes.c_size_t),
        ("WorkingSetSize", ctypes.c_size_t),
        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
        ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
        ("PagefileUsage", ctypes.c_size_t),
        ("PeakPagefileUsage", ctypes.c_size_t),
    ]


def _get_process_rss_mib() -> tuple[float, float]:
    """Return (current_rss_mib, peak_rss_mib) visible to the OS (includes Rust heap)."""
    if sys.platform == "win32":
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        psapi = ctypes.WinDLL("psapi", use_last_error=True)
        kernel32.GetCurrentProcess.restype = wintypes.HANDLE
        psapi.GetProcessMemoryInfo.argtypes = [
            wintypes.HANDLE,
            ctypes.POINTER(_ProcessMemoryCounters),
            wintypes.DWORD,
        ]
        psapi.GetProcessMemoryInfo.restype = wintypes.BOOL
        counters = _ProcessMemoryCounters()
        counters.cb = ctypes.sizeof(_ProcessMemoryCounters)
        handle = kernel32.GetCurrentProcess()
        if psapi.GetProcessMemoryInfo(handle, ctypes.byref(counters), counters.cb):
            mib = 1024 * 1024
            return (
                round(counters.WorkingSetSize / mib, 2),
                round(counters.PeakWorkingSetSize / mib, 2),
            )
        return (0.0, 0.0)
    else:
        resource_mod = importlib.import_module("resource")
        usage = resource_mod.getrusage(resource_mod.RUSAGE_SELF)
        # macOS reports ru_maxrss in bytes; Linux reports KiB
        divisor = (1024 * 1024) if sys.platform == "darwin" else 1024
        peak = round(float(usage.ru_maxrss) / divisor, 2)
        return (peak, peak)


@dataclass
class StressMetric:
    scenario: str
    backend: str
    rows: int
    elapsed_ms: float | None = None
    py_mib: float | None = None
    rss_before_mib: float | None = None
    rss_after_mib: float | None = None
    peak_rss_mib: float | None = None
    isolated: bool = False
    status: str = "ok"
    note: str = ""


_CONTENT_TYPES_BASIC = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    "</Types>"
)
_CONTENT_TYPES_SST = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    "</Types>"
)
_ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
    "</Relationships>"
)
_WORKBOOK_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<sheets><sheet name="RawData" sheetId="1" r:id="rId1"/></sheets>'
    "</workbook>"
)
_WB_RELS_BASIC = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
    "</Relationships>"
)
_WB_RELS_SST = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
    "</Relationships>"
)


def _generate_raw_xlsx(path: Path, num_rows: int, num_cols: int = 15) -> int:
    """Fast deterministic OOXML inlineStr generator (low cardinality + numeric)."""
    headers = [f"col_{c}" for c in range(num_cols)]
    headers[:5] = ["region", "category", "amount", "qty", "code"]
    col_letters = [chr(ord("A") + i) for i in range(num_cols)]
    regions = ("North", "South", "East", "West", "Central", "Latam")
    cats = ("Alpha", "Beta", "Gamma", "Delta")
    total_rows = num_rows + 1
    last_col = col_letters[-1]
    target_marker = max(1, num_rows - 50)

    def _write_sheet_xml(stream: Any) -> None:
        stream.write(
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        )
        stream.write(f'<dimension ref="A1:{last_col}{total_rows}"/>'.encode("ascii"))
        stream.write(b"<sheetData>")
        hdr_cells = "".join(
            f'<c r="{col_letters[c]}1" t="inlineStr"><is><t>{h}</t></is></c>'
            for c, h in enumerate(headers)
        )
        stream.write(f'<row r="1">{hdr_cells}</row>'.encode("ascii"))

        buf: list[str] = []
        for i in range(1, num_rows + 1):
            r = i + 1
            amt = round(100.0 + (i % 500) * 1.25, 2)
            qty = (i % 100) + 1
            code = "NEEDLE_TARGET" if i == target_marker else f"K{i:06d}"
            parts = [
                f'<c r="A{r}" t="inlineStr"><is><t>{regions[i % 6]}</t></is></c>',
                f'<c r="B{r}" t="inlineStr"><is><t>{cats[i % 4]}</t></is></c>',
                f'<c r="C{r}"><v>{amt}</v></c>',
                f'<c r="D{r}"><v>{qty}</v></c>',
                f'<c r="E{r}" t="inlineStr"><is><t>{code}</t></is></c>',
            ]
            for c in range(5, num_cols):
                parts.append(f'<c r="{col_letters[c]}{r}"><v>{(i + c) % 1000}</v></c>')
            buf.append(f'<row r="{r}">{"".join(parts)}</row>')
            if len(buf) >= 2000:
                stream.write("".join(buf).encode("ascii"))
                buf.clear()
        if buf:
            stream.write("".join(buf).encode("ascii"))
        stream.write(b"</sheetData></worksheet>")

    with zipfile.ZipFile(
        path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1
    ) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES_BASIC)
        zf.writestr("_rels/.rels", _ROOT_RELS)
        zf.writestr("xl/workbook.xml", _WORKBOOK_XML)
        zf.writestr("xl/_rels/workbook.xml.rels", _WB_RELS_BASIC)
        with zf.open("xl/worksheets/sheet1.xml", "w") as sheet_stream:
            _write_sheet_xml(sheet_stream)

    return path.stat().st_size


def _generate_shared_strings_xlsx(path: Path, num_rows: int, num_cols: int = 15) -> int:
    """High-cardinality sharedStrings.xml fixture (unique UUID-style descriptions per row)."""
    headers = [f"col_{c}" for c in range(num_cols)]
    headers[:5] = ["uuid", "description", "email", "amount", "qty"]
    col_letters = [chr(ord("A") + i) for i in range(num_cols)]
    total_rows = num_rows + 1
    last_col = col_letters[-1]
    total_unique = num_cols + num_rows * 2  # headers + 2 unique shared strings/row

    def _write_sst(stream: Any) -> None:
        stream.write(
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'count="{total_unique}" uniqueCount="{total_unique}">'.encode("ascii")
        )
        for h in headers:
            stream.write(f"<si><t>{h}</t></si>".encode("ascii"))
        buf: list[str] = []
        for i in range(1, num_rows + 1):
            uid = f"{i:08x}-{(i * 2654435761) & 0xFFFF:04x}-4000-8000-{i:012x}"
            desc = f"Record {i:06d} corporate invoice payload region={(i % 12)} batch={(i % 97)}"
            buf.append(f"<si><t>{uid}</t></si><si><t>{desc}</t></si>")
            if len(buf) >= 2000:
                stream.write("".join(buf).encode("ascii"))
                buf.clear()
        if buf:
            stream.write("".join(buf).encode("ascii"))
        stream.write(b"</sst>")

    def _write_sheet(stream: Any) -> None:
        stream.write(
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + f'<dimension ref="A1:{last_col}{total_rows}"/><sheetData>'.encode("ascii")
        )
        hdr = "".join(
            f'<c r="{col_letters[c]}1" t="s"><v>{c}</v></c>' for c in range(num_cols)
        )
        stream.write(f'<row r="1">{hdr}</row>'.encode("ascii"))
        buf: list[str] = []
        for i in range(1, num_rows + 1):
            r = i + 1
            base_idx = num_cols + (i - 1) * 2
            amt = round(50.0 + (i % 1000) * 0.75, 2)
            parts = [
                f'<c r="A{r}" t="s"><v>{base_idx}</v></c>',
                f'<c r="B{r}" t="s"><v>{base_idx + 1}</v></c>',
                f'<c r="C{r}" t="inlineStr"><is><t>user{i}@corp.example</t></is></c>',
                f'<c r="D{r}"><v>{amt}</v></c>',
                f'<c r="E{r}"><v>{(i % 50) + 1}</v></c>',
            ]
            for c in range(5, num_cols):
                parts.append(f'<c r="{col_letters[c]}{r}"><v>{(i + c) % 1000}</v></c>')
            buf.append(f'<row r="{r}">{"".join(parts)}</row>')
            if len(buf) >= 2000:
                stream.write("".join(buf).encode("ascii"))
                buf.clear()
        if buf:
            stream.write("".join(buf).encode("ascii"))
        stream.write(b"</sheetData></worksheet>")

    with zipfile.ZipFile(
        path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1
    ) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES_SST)
        zf.writestr("_rels/.rels", _ROOT_RELS)
        zf.writestr("xl/workbook.xml", _WORKBOOK_XML)
        zf.writestr("xl/_rels/workbook.xml.rels", _WB_RELS_SST)
        with zf.open("xl/sharedStrings.xml", "w") as sst_stream:
            _write_sst(sst_stream)
        with zf.open("xl/worksheets/sheet1.xml", "w") as sheet_stream:
            _write_sheet(sheet_stream)

    return path.stat().st_size


def _measure_in_process(
    scenario: str,
    backend: str,
    rows: int,
    fn: Callable[[], str],
    *,
    clear_cache: bool = False,
    isolated: bool = False,
) -> StressMetric:
    if clear_cache:
        _validation_cache.clear()
        clear_read_cache()
    gc.collect()
    rss_before, _ = _get_process_rss_mib()
    tracemalloc.start()
    t0 = time.perf_counter()
    try:
        note = fn()
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        _, peak_py = tracemalloc.get_traced_memory()
        rss_after, peak_rss = _get_process_rss_mib()
        return StressMetric(
            scenario=scenario,
            backend=backend,
            rows=rows,
            elapsed_ms=round(elapsed_ms, 2),
            py_mib=round(peak_py / (1024 * 1024), 3),
            rss_before_mib=rss_before,
            rss_after_mib=rss_after,
            peak_rss_mib=peak_rss,
            isolated=isolated,
            status="ok",
            note=note,
        )
    except Exception as exc:
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        rss_after, peak_rss = _get_process_rss_mib()
        return StressMetric(
            scenario=scenario,
            backend=backend,
            rows=rows,
            elapsed_ms=round(elapsed_ms, 2),
            rss_before_mib=rss_before,
            rss_after_mib=rss_after,
            peak_rss_mib=peak_rss,
            isolated=isolated,
            status="error",
            note=f"{type(exc).__name__}: {exc}",
        )
    finally:
        tracemalloc.stop()


def _run_isolated_subprocess(mode: str, xlsx: Path, rows: int) -> list[StressMetric]:
    """Run a heavy benchmark mode in a fresh Python child process for exact Peak RSS."""
    print(f"  -> [subprocess:{mode}] ({rows:,} rows)...", flush=True)
    proc = subprocess.run(
        [
            sys.executable,
            __file__,
            "--worker-mode",
            mode,
            "--worker-file",
            str(xlsx),
            "--worker-rows",
            str(rows),
        ],
        check=True,
        capture_output=True,
        text=True,
        cwd=str(ROOT),
    )
    payload = json.loads(proc.stdout.strip().splitlines()[-1])
    metrics = [StressMetric(**item) for item in payload]
    for m in metrics:
        print(
            f"     {m.scenario:<26} {m.elapsed_ms:>8.1f} ms | "
            f"RSS {m.rss_before_mib}->{m.rss_after_mib} MiB | Peak RSS {m.peak_rss_mib} MiB | {m.note}",
            flush=True,
        )
    return metrics


def _execute_worker(mode: str, xlsx: Path, rows: int) -> list[dict[str, Any]]:
    os.environ["EXCEL_MCP_DIRS"] = str(xlsx.parent)
    out: list[StressMetric] = []
    if mode in ("read_500k_inlinestr", "read_500k_sharedstrings"):
        os.environ["EXCEL_MCP_READ_BACKEND"] = "calamine"
        suffix = "inlineStr" if mode.endswith("inlinestr") else "sharedStrings"
        out.append(
            _measure_in_process(
                f"read_100_{suffix}",
                "calamine",
                rows,
                lambda: f"rows={len(read_excel_range(xlsx, 'RawData', 'A1', offset=0, limit=100, return_metadata=True).data)}",
                clear_cache=True,
                isolated=True,
            )
        )
        out.append(
            _measure_in_process(
                f"profile_50k_{suffix}",
                "calamine",
                rows,
                lambda: f"sampled={profile_worksheet(str(xlsx), 'RawData', sample_rows=50_000)['sampled_data_rows']}",
                clear_cache=False,
                isolated=True,
            )
        )
    elif mode == "multiturn_500k_lru":
        os.environ["EXCEL_MCP_READ_BACKEND"] = "calamine"
        os.environ["EXCEL_MCP_READ_CACHE_TTL"] = "120"
        out.append(
            _measure_in_process(
                "turn1_cold_read_100",
                "calamine_lru",
                rows,
                lambda: f"rows={len(read_excel_range(xlsx, 'RawData', 'A1', offset=0, limit=100, return_metadata=True).data)}",
                clear_cache=True,
                isolated=True,
            )
        )
        out.append(
            _measure_in_process(
                "turn2_warm_deep_100",
                "calamine_lru",
                rows,
                lambda: f"rows={len(read_excel_range(xlsx, 'RawData', 'A1', offset=max(0, rows - 200), limit=100, return_metadata=True).data)}",
                clear_cache=False,
                isolated=True,
            )
        )
        out.append(
            _measure_in_process(
                "turn3_warm_profile_50k",
                "calamine_lru",
                rows,
                lambda: f"sampled={profile_worksheet(str(xlsx), 'RawData', sample_rows=50_000)['sampled_data_rows']}",
                clear_cache=False,
                isolated=True,
            )
        )
        out.append(
            _measure_in_process(
                "turn4_warm_find_late",
                "calamine_lru",
                rows,
                lambda: f"hits={find_cells_in_workbook(str(xlsx), 'NEEDLE_TARGET', 'RawData', search_values=True)['returned_matches']}",
                clear_cache=False,
                isolated=True,
            )
        )
    elif mode == "multiturn_500k_nocache":
        os.environ["EXCEL_MCP_READ_BACKEND"] = "calamine"
        os.environ["EXCEL_MCP_READ_CACHE_TTL"] = "0"
        out.append(
            _measure_in_process(
                "turn1_nocache_read_100",
                "calamine_nocache",
                rows,
                lambda: f"rows={len(read_excel_range(xlsx, 'RawData', 'A1', offset=0, limit=100, return_metadata=True).data)}",
                clear_cache=True,
                isolated=True,
            )
        )
        out.append(
            _measure_in_process(
                "turn2_nocache_deep_100",
                "calamine_nocache",
                rows,
                lambda: f"rows={len(read_excel_range(xlsx, 'RawData', 'A1', offset=max(0, rows - 200), limit=100, return_metadata=True).data)}",
                clear_cache=False,
                isolated=True,
            )
        )
    return [asdict(m) for m in out]


def _run_validation_breakdown(path: Path, rows: int) -> list[StressMetric]:
    limits = resolve_archive_limits(
        streaming_read=True,
        default_max_rows=250_000,
        default_max_cells=1_000_000,
        default_max_worksheet_xml_bytes=50 * 1024 * 1024,
        default_max_uncompressed_bytes=250 * 1024 * 1024,
        default_max_shared_strings=500_000,
        default_max_compression_ratio=100.0,
    )
    size = path.stat().st_size

    def _zip_sizes() -> str:
        with zipfile.ZipFile(path, "r") as zf:
            _stream_validate_zip_sizes(
                zf, zf.infolist(), path.name, size, limits=limits
            )
        return "64KiB CRC/ratio"

    def _rust_fast() -> str:
        _validation_cache.clear()
        _validate_xlsx_archive(
            path, path.name, streaming_read=True, rust_fast_worksheet_scan=True
        )
        return "CRC + byte DTD + meta SAX"

    def _sax_xml() -> str:
        with zipfile.ZipFile(path, "r") as zf:
            for info in zf.infolist():
                lower = info.filename.lstrip("/").lower()
                if lower.endswith((".xml", ".rels")):
                    _stream_validate_xml_member(zf, info, path.name, limits=limits)
        return "defusedxml SAX bounds"

    metrics = [
        _measure_in_process("validate_zip_sizes", "shared", rows, _zip_sizes),
        _measure_in_process("validate_rust_fast", "calamine_guard", rows, _rust_fast),
    ]
    if rows <= 100_000:
        metrics.append(
            _measure_in_process("validate_xml_sax", "openpyxl_guard", rows, _sax_xml)
        )
    return metrics


def _run_100k_comparison(xlsx: Path, rows: int) -> list[StressMetric]:
    results: list[StressMetric] = []
    os.environ["EXCEL_MCP_READ_CACHE_TTL"] = "0"
    for backend in ("openpyxl", "calamine"):
        if backend == "calamine" and not is_calamine_available():
            continue
        os.environ["EXCEL_MCP_READ_BACKEND"] = backend
        if backend == "openpyxl":
            results.append(
                _measure_in_process(
                    "outline",
                    backend,
                    rows,
                    lambda: f"max_r={inspect_workbook_outline(str(xlsx)).sheets[0].max_row}",
                )
            )
        results.extend(
            [
                _measure_in_process(
                    "read_page_start_100",
                    backend,
                    rows,
                    lambda: f"rows={len(read_excel_range(xlsx, 'RawData', 'A1', offset=0, limit=100, return_metadata=True).data)}",
                ),
                _measure_in_process(
                    "read_page_deep_100",
                    backend,
                    rows,
                    lambda: f"rows={len(read_excel_range(xlsx, 'RawData', 'A1', offset=max(0, rows - 200), limit=100, return_metadata=True).data)}",
                ),
                _measure_in_process(
                    "profile_50k",
                    backend,
                    rows,
                    lambda: f"sampled={profile_worksheet(str(xlsx), 'RawData', sample_rows=50_000)['sampled_data_rows']}",
                ),
            ]
        )
    return results


def main() -> int:
    parser = argparse.ArgumentParser(
        description="excel-mcp large-file stress benchmark"
    )
    parser.add_argument(
        "--rows",
        default="100000,500000",
        help="Comma-separated row counts to benchmark (default: 100000,500000)",
    )
    parser.add_argument("--json-out", type=Path, default=None)
    parser.add_argument("--worker-mode", default=None)
    parser.add_argument("--worker-file", type=Path, default=None)
    parser.add_argument("--worker-rows", type=int, default=0)
    args = parser.parse_args()

    if args.worker_mode and args.worker_file:
        print(
            json.dumps(
                _execute_worker(args.worker_mode, args.worker_file, args.worker_rows)
            )
        )
        return 0

    row_counts = [int(x.strip()) for x in args.rows.split(",") if x.strip()]
    has_calamine = is_calamine_available()
    print(f"python-calamine available: {has_calamine}", flush=True)

    all_metrics: list[StressMetric] = []
    with tempfile.TemporaryDirectory(prefix="excel_mcp_stress_") as tmp_str:
        tmp = Path(tmp_str)
        os.environ["EXCEL_MCP_DIRS"] = str(tmp)
        for rows in row_counts:
            xlsx = tmp / f"raw_{rows}x15.xlsx"
            t0 = time.perf_counter()
            file_bytes = _generate_raw_xlsx(xlsx, rows, 15)
            print(
                f"\n=== Fixture inlineStr {rows:,} x 15 ({file_bytes / (1024 * 1024):.2f} MiB) "
                f"in {(time.perf_counter() - t0):.2f}s ===",
                flush=True,
            )
            all_metrics.extend(_run_validation_breakdown(xlsx, rows))
            if rows <= 100_000:
                all_metrics.extend(_run_100k_comparison(xlsx, rows))
            elif has_calamine:
                all_metrics.extend(
                    _run_isolated_subprocess("read_500k_inlinestr", xlsx, rows)
                )
                all_metrics.extend(
                    _run_isolated_subprocess("multiturn_500k_nocache", xlsx, rows)
                )
                all_metrics.extend(
                    _run_isolated_subprocess("multiturn_500k_lru", xlsx, rows)
                )
                sst_xlsx = tmp / f"sst_{rows}x15.xlsx"
                t_sst = time.perf_counter()
                sst_bytes = _generate_shared_strings_xlsx(sst_xlsx, rows, 15)
                print(
                    f"\n=== Fixture sharedStrings (UUIDs) {rows:,} x 15 ({sst_bytes / (1024 * 1024):.2f} MiB) "
                    f"in {(time.perf_counter() - t_sst):.2f}s ===",
                    flush=True,
                )
                all_metrics.extend(
                    _run_isolated_subprocess("read_500k_sharedstrings", sst_xlsx, rows)
                )

        for pivot_rows in (1_000, 10_000):
            pfile = tmp / f"pivot_{pivot_rows}.xlsx"
            _generate_raw_xlsx(pfile, pivot_rows, 6)

            def _run_pivot(p: Path = pfile, pr: int = pivot_rows) -> str:
                return str(
                    create_pivot_table(
                        str(p),
                        "RawData",
                        f"A1:F{pr + 1}",
                        ["region"],
                        ["amount"],
                        ["category"],
                    )["status"]
                )

            all_metrics.append(
                _measure_in_process(
                    f"pivot_{pivot_rows}_rows",
                    "openpyxl_stream",
                    pivot_rows,
                    _run_pivot,
                )
            )

    print(
        f"\n{'Scenario':<26} {'Backend':<16} {'Rows':>9} {'ms':>10} {'Py MiB':>8} {'Peak RSS':>10} {'Iso':>4} Note"
    )
    print("-" * 112)
    for m in all_metrics:
        ms_s = f"{m.elapsed_ms:.2f}" if m.elapsed_ms is not None else "-"
        py_s = f"{m.py_mib:.3f}" if m.py_mib is not None else "-"
        rss_s = f"{m.peak_rss_mib:.2f}" if m.peak_rss_mib is not None else "-"
        iso_s = "yes" if m.isolated else "no"
        print(
            f"{m.scenario:<26} {m.backend:<16} {m.rows:>9,} {ms_s:>10} {py_s:>8} {rss_s:>10} {iso_s:>4} {m.note}"
        )

    if args.json_out is not None:
        args.json_out.write_text(
            json.dumps([asdict(m) for m in all_metrics], indent=2), encoding="utf-8"
        )
        print(f"\nSaved JSON report to {args.json_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
