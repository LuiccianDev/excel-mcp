"""Contracts for local and GitHub quality gates."""

from __future__ import annotations

from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
WORKFLOWS = ROOT / ".github" / "workflows"


def _read(name: str) -> str:
    return (WORKFLOWS / name).read_text(encoding="utf-8")


def test_ci_uses_uv_quality_gates_and_supported_python_matrix() -> None:
    ci = _read("ci.yml")
    assert "Verify PR does not bump version directly" in ci
    assert "uv lock --check" in ci
    assert "uv sync --frozen --all-groups" in ci
    assert "uv run --frozen ruff check" in ci
    assert "uv run --frozen ruff format --check" in ci
    assert "uv run --frozen mypy src" in ci
    assert "uv run --frozen pytest --cov" in ci
    assert "uv run --frozen python scripts/check-repository-consistency.py" in ci
    assert "uv run --frozen python -m build" in ci
    for version in ("3.11", "3.12", "3.13", "3.14"):
        assert version in ci
    assert "cancel-in-progress: true" in ci
    assert "paths-ignore:" in ci


def test_ci_audits_dependencies_and_reviews_pull_requests() -> None:
    ci = _read("ci.yml")
    assert "uv run --frozen pip-audit --local --skip-editable" in ci
    assert "actions/dependency-review-action@" in ci
    assert "fail-on-severity: moderate" in ci


def test_codeql_and_release_workflows_use_safe_triggers_and_uv() -> None:
    codeql = _read("codeql.yml")
    release = _read("bump-and-release.yml")
    assert "cancel-in-progress: true" in codeql
    assert "paths-ignore:" in codeql
    assert "'python'" in codeql
    assert "'actions'" in codeql
    assert "queries: security-extended" in codeql
    assert "uv sync --frozen --all-groups" in release
    assert "uv run --frozen python scripts/bump-version.py" in release
    assert "uv run --frozen python scripts/extract-release-notes.py" in release
    assert "cancel-in-progress: true" in release


def test_dependabot_monitors_python_and_github_actions() -> None:
    dependabot_path = ROOT / ".github" / "dependabot.yml"
    assert dependabot_path.is_file()
    dependabot = dependabot_path.read_text(encoding="utf-8")
    assert 'package-ecosystem: "uv"' in dependabot
    assert 'package-ecosystem: "github-actions"' in dependabot


def test_security_policy_documents_branches_private_reporting_and_sla() -> None:
    security = (ROOT / "SECURITY.md").read_text(encoding="utf-8")
    assert "| 2.4.x | Supported |" in security
    assert "2.0.x - 2.3.x" in security
    assert "< 2.0.0" in security
    assert "GitHub Private Vulnerability Reporting" in security
    assert "luicciandev@gmail.com" in security
    assert "Within 48 hours" in security
    assert "Coordinated public disclosure" in security


def test_uv_is_the_only_local_quality_gate() -> None:
    assert not (ROOT / ".pre-commit-config.yaml").exists()
    pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert "pre-commit" not in pyproject
    assert "uv run ruff check ." in (ROOT / "README.md").read_text(encoding="utf-8")
