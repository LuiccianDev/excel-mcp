#!/usr/bin/env python3
"""Large-file stress benchmark comparing openpyxl vs optional python-calamine (Rust).

Generates deterministic raw tabular .xlsx fixtures (default: 100,000 and 500,000 rows)
in a temporary directory and measures:
- Phase breakdown of validation (ZIP size/ratio vs defusedxml SAX)
- Workbook load + first-page read (`offset=0, limit=100`)
- Deep-offset paginated read (`offset=rows-200, limit=100`)
- Column profiling (`profile_worksheet`, 50k sample)
- Late-sheet literal value search (`find_cells_in_workbook`, `search_values=True`)
- Dynamic summary table (`create_pivot_table`) at 1,000 and 10,000 rows
- Isolated peak Python RAM (`tracemalloc`) and process elapsed time

Usage:
    uv run --no-sync python scripts/benchmark-stress.py
    uv run --no-sync python scripts/benchmark-stress.py --rows 100000,500000
    uv run --no-sync python scripts/benchmark-stress.py --rows 100000 --json-out stress.json
"""

from __future__ import annotations

import argparse
from collections.abc import Callable
from dataclasses import asdict, dataclass
import gc
import json
import os
from pathlib import Path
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
    _validation_cache,
)
from excel_mcp.core._io_archive_limits import resolve_archive_limits
from excel_mcp.core._read_backend import is_calamine_available
from excel_mcp.core._search_outline import inspect_workbook_outline
from excel_mcp.core.data import read_excel_range
from excel_mcp.core.pivot import create_pivot_table
from excel_mcp.core.search import find_cells_in_workbook, profile_worksheet


@dataclass
class StressMetric:
    scenario: str
    backend: str
    rows: int
    elapsed_ms: float | None = None
    peak_py_mib: float | None = None
    status: str = "ok"
    note: str = ""


def _generate_raw_xlsx(path: Path, num_rows: int, num_cols: int = 15) -> int:
    """Fast deterministic OOXML raw-table generator using direct streaming XML."""
    headers = [f"col_{c}" for c in range(num_cols)]
    headers[0] = "region"
    headers[1] = "category"
    headers[2] = "amount"
    headers[3] = "qty"
    headers[4] = "code"

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="RawData" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        "</Relationships>"
    )
    col_letters = [chr(ord("A") + i) for i in range(num_cols)]
    regions = ("North", "South", "East", "West", "Central", "Latam")
    cats = ("Alpha", "Beta", "Gamma", "Delta")
    total_rows = num_rows + 1
    last_col = col_letters[-1]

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
        target_marker = max(1, num_rows - 50)
        for i in range(1, num_rows + 1):
            r = i + 1
            reg = regions[i % 6]
            cat = cats[i % 4]
            amt = round(100.0 + (i % 500) * 1.25, 2)
            qty = (i % 100) + 1
            code = "NEEDLE_TARGET" if i == target_marker else f"K{i:06d}"
            parts = [
                f'<c r="A{r}" t="inlineStr"><is><t>{reg}</t></is></c>',
                f'<c r="B{r}" t="inlineStr"><is><t>{cat}</t></is></c>',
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
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        with zf.open("xl/worksheets/sheet1.xml", "w") as sheet_stream:
            _write_sheet_xml(sheet_stream)

    return path.stat().st_size


def _measure(
    scenario: str,
    backend: str,
    rows: int,
    fn: Callable[[], str],
    *,
    clear_cache: bool = False,
) -> StressMetric:
    print(f"  -> {scenario} [{backend}] ({rows:,} rows)...", flush=True)
    if clear_cache:
        _validation_cache.clear()
    gc.collect()
    tracemalloc.start()
    t0 = time.perf_counter()
    try:
        note = fn()
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        _, peak_bytes = tracemalloc.get_traced_memory()
        print(
            f"     done in {elapsed_ms:.1f} ms | py peak {peak_bytes / (1024 * 1024):.3f} MiB | {note}",
            flush=True,
        )
        return StressMetric(
            scenario=scenario,
            backend=backend,
            rows=rows,
            elapsed_ms=round(elapsed_ms, 2),
            peak_py_mib=round(peak_bytes / (1024 * 1024), 3),
            status="ok",
            note=note,
        )
    except Exception as exc:
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        return StressMetric(
            scenario=scenario,
            backend=backend,
            rows=rows,
            elapsed_ms=round(elapsed_ms, 2),
            status="error",
            note=f"{type(exc).__name__}: {exc}",
        )
    finally:
        tracemalloc.stop()


def _run_validation_breakdown(path: Path, rows: int) -> list[StressMetric]:
    limits = resolve_archive_limits(
        streaming_read=True,
        default_max_rows=250_000,
        default_max_cells=1_000_000,
        default_max_worksheet_xml_bytes=50 * 1024 * 1024,
        default_max_uncompressed_bytes=250 * 1024 * 1024,
        default_max_shared_strings=500_000,
    )
    size = path.stat().st_size

    def _zip_sizes() -> str:
        with zipfile.ZipFile(path, "r") as zf:
            _stream_validate_zip_sizes(
                zf, zf.infolist(), path.name, size, limits=limits
            )
        return "streaming 64KiB CRC/ratio"

    def _sax_xml() -> str:
        with zipfile.ZipFile(path, "r") as zf:
            for info in zf.infolist():
                lower = info.filename.lstrip("/").lower()
                if lower.endswith((".xml", ".rels")):
                    _stream_validate_xml_member(zf, info, path.name, limits=limits)
        return "defusedxml SAX bounds"

    def _rust_fast_validate() -> str:
        from excel_mcp.core._io_archive import _validate_xlsx_archive

        _validation_cache.clear()
        _validate_xlsx_archive(
            path,
            path.name,
            streaming_read=True,
            rust_fast_worksheet_scan=True,
        )
        return "CRC + ratio + byte DTD + meta SAX"

    metrics = [
        _measure("validate_zip_sizes", "shared", rows, _zip_sizes),
        _measure("validate_rust_fast", "calamine_guard", rows, _rust_fast_validate),
    ]
    if rows <= 100_000:
        metrics.append(_measure("validate_xml_sax", "openpyxl_guard", rows, _sax_xml))
    return metrics


def _run_backend_suite(path: Path, rows: int, backend: str) -> list[StressMetric]:
    prev = os.environ.get("EXCEL_MCP_READ_BACKEND")
    os.environ["EXCEL_MCP_READ_BACKEND"] = backend
    try:
        results = [
            _measure(
                "read_page_start_100",
                backend,
                rows,
                lambda: f"rows={len(read_excel_range(path, 'RawData', 'A1', offset=0, limit=100, return_metadata=True).data)}",
            ),
            _measure(
                "read_page_deep_100",
                backend,
                rows,
                lambda: f"rows={len(read_excel_range(path, 'RawData', 'A1', offset=max(0, rows - 200), limit=100, return_metadata=True).data)}",
            ),
            _measure(
                "profile_50k",
                backend,
                rows,
                lambda: f"sampled={profile_worksheet(str(path), 'RawData', sample_rows=50_000)['sampled_data_rows']}",
            ),
            _measure(
                "find_literal_late",
                backend,
                rows,
                lambda: f"hits={find_cells_in_workbook(str(path), 'NEEDLE_TARGET', 'RawData', search_values=True)['returned_matches']}",
            ),
        ]
        if backend == "openpyxl":
            results.insert(
                0,
                _measure(
                    "outline",
                    backend,
                    rows,
                    lambda: f"max_r={inspect_workbook_outline(str(path)).sheets[0].max_row}",
                ),
            )
        return results
    finally:
        if prev is None:
            os.environ.pop("EXCEL_MCP_READ_BACKEND", None)
        else:
            os.environ["EXCEL_MCP_READ_BACKEND"] = prev


def main() -> int:
    parser = argparse.ArgumentParser(
        description="excel-mcp large-file stress benchmark"
    )
    parser.add_argument(
        "--rows",
        default="100000,500000",
        help="Comma-separated row counts to benchmark (default: 100000,500000)",
    )
    parser.add_argument(
        "--json-out",
        type=Path,
        default=None,
        help="Optional output path for JSON results",
    )
    parser.add_argument(
        "--include-openpyxl-at",
        type=int,
        default=100_000,
        help="Skip openpyxl comparison above this row count unless raised (default: 100000)",
    )
    args = parser.parse_args()

    row_counts = [int(x.strip()) for x in args.rows.split(",") if x.strip()]
    has_calamine = is_calamine_available()
    print(f"python-calamine available: {has_calamine}")

    all_metrics: list[StressMetric] = []
    with tempfile.TemporaryDirectory(prefix="excel_mcp_stress_") as tmp_str:
        tmp = Path(tmp_str)
        for rows in row_counts:
            xlsx = tmp / f"raw_{rows}x15.xlsx"
            t_gen = time.perf_counter()
            file_bytes = _generate_raw_xlsx(xlsx, rows, 15)
            print(
                f"\n=== Fixture {rows:,} x 15 ({file_bytes / (1024 * 1024):.2f} MiB compressed) "
                f"generated in {(time.perf_counter() - t_gen):.2f}s ==="
            )
            all_metrics.extend(_run_validation_breakdown(xlsx, rows))
            # Warm validation cache once before comparing pure backend timings
            if rows <= args.include_openpyxl_at:
                all_metrics.extend(_run_backend_suite(xlsx, rows, "openpyxl"))
            else:
                print(
                    f"Skipping openpyxl full comparison for {rows:,} rows "
                    f"(use --include-openpyxl-at {rows} to force)."
                )
            if has_calamine:
                all_metrics.extend(_run_backend_suite(xlsx, rows, "calamine"))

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

            m = _measure(
                f"pivot_{pivot_rows}_rows",
                "openpyxl_stream",
                pivot_rows,
                _run_pivot,
            )
            all_metrics.append(m)

    print(
        f"\n{'Scenario':<26} {'Backend':<16} {'Rows':>9} {'ms':>10} {'Py MiB':>9} {'Status':<7} Note"
    )
    print("-" * 100)
    for m in all_metrics:
        ms_str = f"{m.elapsed_ms:.2f}" if m.elapsed_ms is not None else "-"
        mib_str = f"{m.peak_py_mib:.3f}" if m.peak_py_mib is not None else "-"
        print(
            f"{m.scenario:<26} {m.backend:<16} {m.rows:>9,} {ms_str:>10} {mib_str:>9} {m.status:<7} {m.note}"
        )

    if args.json_out is not None:
        args.json_out.write_text(
            json.dumps([asdict(m) for m in all_metrics], indent=2), encoding="utf-8"
        )
        print(f"\nSaved JSON report to {args.json_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
