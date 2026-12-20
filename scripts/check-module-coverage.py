#!/usr/bin/env python3
"""Enforce a per-module minimum coverage floor from a coverage.py JSON report."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any


REQUIRED_MODULES: tuple[str, ...] = (
    "src/excel_mcp/__init__.py",
    "src/excel_mcp/__main__.py",
    "src/excel_mcp/tools/batch_tools.py",
    "src/excel_mcp/core/structure.py",
)


def _normalize_path(path: str) -> str:
    return path.replace("\\", "/")


def check_coverage_report(
    report_path: Path,
    min_coverage: float = 80.0,
    required_modules: tuple[str, ...] = REQUIRED_MODULES,
) -> list[str]:
    """Return a list of violation messages for modules below ``min_coverage``."""
    payload: dict[str, Any] = json.loads(report_path.read_text(encoding="utf-8"))
    files_raw: dict[str, dict[str, Any]] = payload.get("files", {})
    files = {_normalize_path(path): meta for path, meta in files_raw.items()}

    errors: list[str] = []
    for required in required_modules:
        if required not in files:
            errors.append(f"Required module missing from coverage report: {required}")

    for path, meta in sorted(files.items()):
        if not path.startswith("src/excel_mcp/"):
            continue
        summary = meta.get("summary", {})
        percent = float(summary.get("percent_covered", 0.0))
        if percent < min_coverage:
            errors.append(
                f"{path}: {percent:.2f}% is below per-module floor of {min_coverage:.2f}%"
            )

    return errors


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "report",
        type=Path,
        default=Path("coverage.json"),
        nargs="?",
        help="Path to the coverage.py JSON report (default: coverage.json).",
    )
    parser.add_argument(
        "--min-coverage",
        type=float,
        default=80.0,
        help="Minimum required coverage percentage per module (default: 80.0).",
    )
    args = parser.parse_args(argv)

    if not args.report.exists():
        print(f"ERROR: Coverage report not found: {args.report}", file=sys.stderr)
        return 1

    errors = check_coverage_report(args.report, min_coverage=args.min_coverage)
    if errors:
        print("Per-module coverage gate failed:", file=sys.stderr)
        for error in errors:
            print(f"  - {error}", file=sys.stderr)
        return 1

    print(
        f"Per-module coverage gate passed (all src/excel_mcp modules >= {args.min_coverage:.1f}%)."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
