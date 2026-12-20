# Performance & Security Architecture

This document summarizes the streaming I/O architecture, security hardening controls, and reproducible medium-scale benchmark methodology for `excel-mcp` (`luiccian-excel-mcp`).

---

## 1. Streaming Workbook & OOXML Pipeline

Single-pass workbook generation avoids materializing large worksheet DOM trees during both serialization and post-save integrity checks.

```mermaid
flowchart LR
    A["build_single_pass_workbook"] --> B["write_only=True<br/>(_builder_stream.py)"]
    B --> C["wb.save() to temp file"]
    C --> D["_verify_saved_xlsx_archive<br/>O(64 KiB) CRC-32 + defusedxml SAX"]
    D --> E["apply_dynamic_array_metadata<br/>O(64 KiB) byte scan + SAX"]
    E --> F["atomic os.replace"]
```

- **Write-Only Streaming (`src/excel_mcp/core/_builder_stream.py`):** Supports merged `title` banners (using `CompiledWorkbookStyles.banner`), `auto_totals`, `auto_filter`, `freeze_panes`, precomputed column widths, and native charts. Only sheets with inline `data_validations` fall back to standard mode.
- **Post-Save Verification (`src/excel_mcp/core/_io_archive.py`):** Verifies required OOXML package parts, ZIP CRC-32 checksums, and XML well-formedness in a single `O(64 KiB)` streaming pass using `defusedxml.expatreader` (`forbid_dtd=True`, `forbid_entities=True`, `forbid_external=True`).
- **Dynamic Array Scanning (`src/excel_mcp/core/_ooxml_formula_scan.py`):** Scans worksheet XML in 64 KiB chunks with a 2-byte boundary overlap for `<f` / `:f` tags, then runs a namespace-aware SAX handler that short-circuits on the first dynamic array formula. Unmodified archive members are copied directly in chunks when rewriting metadata.
- **Modular Helper Layout:** Core modules stay within 600 lines each and functions within 150 lines (`_io_archive.py`, `_io_locks.py`, `_ooxml_formula_scan.py`, `_ooxml_function_sets.py`, `_builder_extras.py`, `_data_bounds.py`, `_pivot_helpers.py`, `_search_outline.py`, `_search_regex.py`, `_structure_tables.py`).

---

## 2. Security Controls Matrix

| Control Area | Implementation | Scope |
| :--- | :--- | :--- |
| Directory sandbox | Fail-closed `EXCEL_MCP_DIRS` parsing + `safe_io.py` (`dir_fd`/`O_NOFOLLOW` on POSIX, `os.lstat` checks on Windows) | All file read, write, and list operations |
| Host-path redaction | `exception_tools.py` normalizes and strips host directories on Windows and POSIX | All returned error payloads |
| Archive bomb & XXE defense | Entry count, uncompressed byte budget, compression ratio checks, and `defusedxml` SAX parser with bounded 128-entry LRU cache | Inbound `workbook_session` and outbound `atomic_save` |
| Formula & DDE sanitization | `validate_formula_secure` across formula tools, validations, conditional formats, banners, and headers | All mutating and batch build paths |
| Worksheet protection | SHA-512 password hashing | `excel_protect_sheet` |
| Regex ReDoS defense | Static nested-quantifier analysis plus `regex` per-cell timeout and wall-time cap | `excel_find_cells` |
| Concurrency & cleanup | `_PathLockRegistry` reader-writer locks, stale `.tmp_*` cleanup, `_cells.clear()` on session exit | Multi-call and threaded access |
| Error & serialization contract | `_ErrorEnvelopeMiddleware` (`isError=true`) and `_SingleChannelSerializationMiddleware` | Both `compound` and `full` MCP modes |
| Supply chain & verification | PEP 440 dependency bounds, `scripts/smoke-test-dist.py`, `scripts/verify-ooxml-libreoffice.py`, `SECURITY.md` policy checks | CI and tag-driven releases |

---

## 3. Benchmark Methodology & Verified Results

`scripts/benchmark-suite.py` separates wall-clock latency (1 warmup + 3 measured runs without `tracemalloc`) from isolated peak RAM profiling (`gc.collect()` + `tracemalloc`). It targets medium-scale report workloads rather than database-scale dumps.

> [!NOTE]
> `scripts/` is excluded from the PyPI wheel and sdist distributions via Hatchling build targets.

### Run Locally

```bash
uv run python scripts/benchmark-suite.py
uv run python scripts/benchmark-suite.py --compare-ref master
uv run python scripts/benchmark-suite.py --compare-ref master --json-out benchmark_report.json
```

### Verified Summary (`master` vs Consolidated Branch)

| Scenario | Category | `master` ms | Current ms | Speedup | `master` MiB | Current MiB | Payload (base -> current) |
| :--- | :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| `build_2000x15_plain` | Build | 5707.59 | 1140.24 | 5.01x | 12.429 | 0.931 | - |
| `build_2000x15_totals_chart` | Build | 5047.67 | 896.88 | 5.63x | 12.445 | 0.950 | - |
| `build_2000x15_banner` | Build | 5000.09 | 958.52 | 5.22x | 12.437 | 0.933 | - |
| `build_2000x15_dv_standard` | Build | 5063.81 | 926.68 | 5.46x | 12.425 | 12.443 | - |
| `build_500x15_report` | Build | 1355.37 | 1204.59 | 1.13x | 3.149 | 0.580 | - |
| `outline_3sheets_1000x15` | Outline | 347.81 | 355.77 | 0.98x | 3.204 | 1.462 | 1138 -> 1307 |
| `read_100x15` | Read | 48.53 | 30.06 | 1.61x | 7.301 | 0.950 | 15249 -> 17314 |
| `read_1000x15` | Read | 234.69 | 217.02 | 1.08x | 7.301 | 3.090 | 163739 -> 184707 |
| `find_literal_50` | Search | 90.48 | 77.41 | 1.17x | 7.300 | 0.851 | 4236 -> 1780 |
| `find_regex_safe` | Search | 48.78 | 38.75 | 1.26x | 7.300 | 0.859 | 4200 -> 1744 |
| `profile_1000x15` | Profile | 251.66 | 189.55 | 1.33x | 3.203 | 1.462 | 2415 -> 2430 |
| `sort_500x8_formulas` | Mutate | 970.47 | 509.29 | 1.91x | 3.574 | 2.275 | - |
| `mcp_stdio_compound` | MCP | 13776.39 | 9548.50 | 1.44x | 0.147 | 0.696 | 10520 -> 39992 B (strict schemas) |
| `mcp_stdio_full` | MCP | 5211.17 | 7518.76 | 0.69x | 0.482 | 0.706 | 38264 -> 57415 B |

- `mcp_stdio_compound` exposes full typed Draft 2020-12 action schemas while staying **30.3% smaller** than `full` mode (`39,992 B` vs `57,415 B`).
- `find_cells` reduces payload size by **~58%** by grouping results per sheet.
- `read_excel_range_structured` adds `{"row": N, "values": [...]}` wrappers to prevent off-by-one row-index bugs in sparse reads while remaining faster and lower-memory than `master`.

---

## 4. Large-File Read Acceleration (`[fast]` Extra & Session Cache)

For raw tabular `.xlsx` files up to Excel's `1,048,576`-row ceiling, installing `luiccian-excel-mcp[fast]` enables `src/excel_mcp/core/_read_backend.py` (`python-calamine` via PyO3/Rust) while keeping the base distribution `py3-none-any`:

- **Configurable Streaming Read Bounds (`_io_archive_limits.py`):** In `streaming_read=True` mode, limits expand cleanly (`EXCEL_MCP_MAX_READ_ROWS=1_048_576`, `EXCEL_MCP_MAX_READ_CELLS=64_000_000`, `EXCEL_MCP_MAX_READ_SHEET_BYTES=512 MiB`, `EXCEL_MCP_MAX_READ_COMPRESSION_RATIO=250.0` capped at `500.0`) while strict edit/DOM mode preserves `250k` rows / `1M` cells / `100.0` compression ratio and isolated cache keys (`"strict" | "stream_py" | "stream_rs"`).
- **Anti-DoS Parity:** Worksheet XML scans with the Rust backend enforce streaming CRC-32, byte limits, ratio bounds, and `<!DOCTYPE` / `<!ENTITY` byte detection across 64 KiB chunk boundaries, while metadata XMLs (`workbook.xml`, `styles.xml`, `sharedStrings.xml`, `.rels`) always run strict `defusedxml` SAX validation.
- **Per-Entry Locked LRU Cache:** Caches up to `2` parsed `CalamineWorkbookAdapter` instances (including parsed sheets, `64 MiB` total compressed budget with `<= 100 MiB` single-file ceiling, preventive pre-load eviction, `EXCEL_MCP_READ_CACHE_TTL=120` s) with immediate OS file-handle release, per-entry `RLock`, and automatic eviction via `invalidate_read_cache` on every save.
- **Formulas & Future Analytics Path:** Reads requesting `include_formulas=True` fall back transparently to `openpyxl` (`data_only=False`), since `calamine` exposes cached formula values. Future columnar cleaning/aggregation enhancements target `fastexcel` + `polars`/`duckdb` rather than a custom Rust crate.

Run the large-file stress suite (measuring isolated child-process Peak RSS and `sharedStrings.xml` high-cardinality tables):

```bash
uv run python -u scripts/benchmark-stress.py --rows 100000,500000
```

---

## 5. Verification Commands

```bash
uv run ruff check .
uv run ruff format --check .
uv run mypy src scripts
uv run python scripts/check-repository-consistency.py
uv run pytest --cov --cov-report=term-missing
uv build
uv run python scripts/smoke-test-dist.py
```

For full tool parameter documentation, see [TOOLS.md](TOOLS.md). For vulnerability reporting and supported versions, see [SECURITY.md](../SECURITY.md).
