"""Repository hygiene contracts for contributors and documentation."""

from __future__ import annotations

import tomllib
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def _expected_minor_series(pyproject_path: Path = ROOT / "pyproject.toml") -> str:
    with pyproject_path.open("rb") as handle:
        version = str(tomllib.load(handle)["project"]["version"])
    major, minor, *_ = version.split(".")
    return f"{major}.{minor}.x"


def test_contributor_and_github_templates_exist() -> None:
    required = [
        ROOT / "CONTRIBUTING.md",
        ROOT / ".github" / "pull_request_template.md",
        ROOT / ".github" / "ISSUE_TEMPLATE" / "bug_report.yml",
        ROOT / ".github" / "ISSUE_TEMPLATE" / "feature_request.yml",
        ROOT / ".github" / "ISSUE_TEMPLATE" / "config.yml",
    ]
    assert all(path.exists() for path in required)


def test_documentation_uses_supported_uv_workflow() -> None:
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    security = (ROOT / "SECURITY.md").read_text(encoding="utf-8")
    assert "uvx luiccian-excel-mcp" in readme
    assert "uv sync --all-groups" in readme
    assert "EXCEL_MCP_DIRS" in security
    assert _expected_minor_series() in security


def test_expected_minor_series_tracks_pyproject_version(tmp_path: Path) -> None:
    sample = tmp_path / "pyproject.toml"
    sample.write_text('[project]\nversion = "3.7.2"\n', encoding="utf-8")
    assert _expected_minor_series(sample) == "3.7.x"


def test_documentation_contains_no_retired_tool_names() -> None:
    documents = [
        ROOT / "README.md",
        ROOT / "SECURITY.md",
        ROOT / "docs" / "TOOLS.md",
        *ROOT.glob("skills/*/SKILL.md"),
    ]
    combined = "\n".join(path.read_text(encoding="utf-8") for path in documents)
    for retired in ("build_sheet", "search_text", "primary_filename"):
        assert retired not in combined


def test_security_policy_requests_private_reporting_and_reproduction() -> None:
    security = (ROOT / "SECURITY.md").read_text(encoding="utf-8")
    assert "Do not create public GitHub issues" in security
    assert "Steps or proof-of-concept" in security
    assert "environment details" in security
