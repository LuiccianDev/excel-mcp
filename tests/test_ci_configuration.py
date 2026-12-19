"""Contracts for local and GitHub quality gates."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
WORKFLOWS = ROOT / ".github" / "workflows"


def _read(name: str) -> str:
    return (WORKFLOWS / name).read_text(encoding="utf-8")


def test_ci_uses_uv_quality_gates_and_supported_python_matrix() -> None:
    ci = _read("ci.yml")
    assert "Verify PR does not bump version directly" in ci
    assert "uv lock --check" in ci
    assert "uv sync --all-groups" in ci
    assert "uv run ruff check" in ci
    assert "uv run ruff format --check" in ci
    assert "uv run mypy src scripts" in ci
    assert "uv run pytest --cov" in ci
    assert "scripts/check-module-coverage.py" in ci
    for version in ("3.11", "3.12", "3.13", "3.14"):
        assert version in ci
    assert "cancel-in-progress: true" in ci
    assert "paths-ignore:" in ci


def test_ci_defines_tiered_cross_os_jobs_and_tracks_docs_and_skills() -> None:
    ci = _read("ci.yml")
    for job_name in ("lint-and-hygiene:", "test-linux:", "test-cross-platform:"):
        assert job_name in ci
    assert "windows-latest" in ci
    assert "macos-latest" in ci

    push_block = ci.split("pull_request:", 1)[0]
    for must_not_ignore in ("'**.md'", "'docs/**'", "'skills/**'"):
        assert must_not_ignore not in push_block


def test_module_coverage_gate_enforces_per_module_floor(tmp_path: Path) -> None:
    script = ROOT / "scripts" / "check-module-coverage.py"
    report = tmp_path / "coverage.json"

    passing_payload = {
        "files": {
            "src/excel_mcp/__init__.py": {"summary": {"percent_covered": 100.0}},
            "src/excel_mcp/__main__.py": {"summary": {"percent_covered": 92.5}},
            "src/excel_mcp/tools/batch_tools.py": {
                "summary": {"percent_covered": 88.0}
            },
            "src/excel_mcp/core/structure.py": {"summary": {"percent_covered": 84.0}},
        }
    }
    report.write_text(json.dumps(passing_payload), encoding="utf-8")
    ok = subprocess.run(
        [sys.executable, str(script), str(report), "--min-coverage", "80"],
        capture_output=True,
        text=True,
        check=False,
    )
    assert ok.returncode == 0, ok.stderr

    failing_payload = {
        "files": {
            **passing_payload["files"],
            "src/excel_mcp/core/structure.py": {"summary": {"percent_covered": 77.0}},
        }
    }
    report.write_text(json.dumps(failing_payload), encoding="utf-8")
    fail = subprocess.run(
        [sys.executable, str(script), str(report), "--min-coverage", "80"],
        capture_output=True,
        text=True,
        check=False,
    )
    assert fail.returncode == 1
    assert "src/excel_mcp/core/structure.py" in fail.stderr


def test_codeql_and_release_workflows_use_safe_triggers_and_uv() -> None:
    codeql = _read("codeql.yml")
    release = _read("bump-and-release.yml")
    assert "cancel-in-progress: true" in codeql
    assert "paths-ignore:" in codeql
    assert "uv sync --all-groups" in release
    assert "uv run python scripts/bump-version.py" in release
    assert "uv run python scripts/extract-release-notes.py" in release
    assert "cancel-in-progress: true" in release


def test_uv_is_the_only_local_quality_gate() -> None:
    assert not (ROOT / ".pre-commit-config.yaml").exists()
    pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert "pre-commit" not in pyproject
    assert "uv run ruff check ." in (ROOT / "README.md").read_text(encoding="utf-8")
