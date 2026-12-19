"""Regression tests for atomic release metadata synchronization."""

from __future__ import annotations

import importlib.util
import json
import re
import subprocess
from pathlib import Path

import pytest


ROOT = Path(__file__).resolve().parents[1]


def _load_bump_module():
    spec = importlib.util.spec_from_file_location(
        "bump_version", ROOT / "scripts" / "bump-version.py"
    )
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_bump_files_updates_manifest_version(tmp_path: Path) -> None:
    (tmp_path / "pyproject.toml").write_text('version = "1.0.0"\n', encoding="utf-8")
    (tmp_path / "CHANGELOG.md").write_text("## [Unreleased]\n", encoding="utf-8")
    (tmp_path / "manifest.json").write_text(
        json.dumps({"version": "1.0.0"}), encoding="utf-8"
    )

    _load_bump_module().bump_files("1.0.1", tmp_path)

    manifest = json.loads((tmp_path / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["version"] == "1.0.1"


def _load_script(filename: str):
    name = filename.replace("-", "_").removesuffix(".py")
    spec = importlib.util.spec_from_file_location(name, ROOT / "scripts" / filename)
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _project_version() -> str:
    match = re.search(
        r'^version = "([^"]+)"',
        (ROOT / "pyproject.toml").read_text(encoding="utf-8"),
        flags=re.MULTILINE,
    )
    assert match
    return match.group(1)


def test_consistency_check_rejects_tag_that_differs_from_version(capsys) -> None:
    module = _load_script("check-repository-consistency.py")

    assert module.main(["--tag", "v0.0.1"]) == 1
    assert "Tag v0.0.1 does not match pyproject version" in capsys.readouterr().err


def test_consistency_check_accepts_matching_tag() -> None:
    module = _load_script("check-repository-consistency.py")

    assert module.main(["--tag", f"v{_project_version()}"]) == 0


def _git(root: Path, *args: str) -> str:
    result = subprocess.run(
        ["git", "-c", "user.name=t", "-c", "user.email=t@t", *args],
        cwd=root,
        check=True,
        capture_output=True,
        text=True,
    )
    return result.stdout.strip()


def _repo_with_version(root: Path, version: str) -> str:
    _git(root, "init", "-q")
    (root / "pyproject.toml").write_text(f'version = "{version}"\n', encoding="utf-8")
    _git(root, "add", ".")
    _git(root, "commit", "-q", "-m", "init")
    return _git(root, "rev-parse", "HEAD")


def _bump(root: Path, version: str) -> None:
    (root / "pyproject.toml").write_text(f'version = "{version}"\n', encoding="utf-8")
    _git(root, "commit", "-q", "-am", "bump")


def test_release_state_false_when_version_unchanged(tmp_path: Path) -> None:
    previous = _repo_with_version(tmp_path, "1.0.0")
    (tmp_path / "README.md").write_text("docs\n", encoding="utf-8")
    _git(tmp_path, "add", ".")
    _git(tmp_path, "commit", "-q", "-m", "docs")

    state = _load_script("release-state.py").release_state(tmp_path, previous)

    assert state == {"version": "1.0.0", "tag": "v1.0.0", "should_release": "false"}


def test_release_state_true_when_version_changed_and_tag_missing(
    tmp_path: Path,
) -> None:
    previous = _repo_with_version(tmp_path, "1.0.0")
    _bump(tmp_path, "1.0.1")

    state = _load_script("release-state.py").release_state(tmp_path, previous)

    assert state == {"version": "1.0.1", "tag": "v1.0.1", "should_release": "true"}


def test_release_state_false_when_tag_already_exists(tmp_path: Path) -> None:
    previous = _repo_with_version(tmp_path, "1.0.0")
    _bump(tmp_path, "1.0.1")
    _git(tmp_path, "tag", "v1.0.1")

    state = _load_script("release-state.py").release_state(tmp_path, previous)

    assert state["should_release"] == "false"


def test_release_state_without_previous_ref_only_checks_tag(tmp_path: Path) -> None:
    _repo_with_version(tmp_path, "1.0.0")

    module = _load_script("release-state.py")

    assert module.release_state(tmp_path, None)["should_release"] == "true"
    _git(tmp_path, "tag", "v1.0.0")
    assert module.release_state(tmp_path, None)["should_release"] == "false"


def test_calculate_next_version_rejects_downgrade_or_invalid_semver() -> None:
    module = _load_bump_module()
    assert module.calculate_next_version("2.4.0", "custom", "2.4.1") == "2.4.1"

    with pytest.raises(ValueError, match="strictly greater"):
        module.calculate_next_version("2.4.0", "custom", "2.4.0")

    with pytest.raises(ValueError, match="strictly greater"):
        module.calculate_next_version("2.4.0", "custom", "2.3.9")

    with pytest.raises(ValueError, match="standard semver"):
        module.calculate_next_version("2.4.0", "custom", "2.4.0-rc1")


def test_ensure_unreleased_notes_requires_non_empty_entries(tmp_path: Path) -> None:
    module = _load_bump_module()
    changelog = tmp_path / "CHANGELOG.md"

    changelog.write_text(
        "## [Unreleased]\n\n---\n\n## [2.4.0] - 2026-11-18\n- x\n", encoding="utf-8"
    )
    with pytest.raises(ValueError, match="empty"):
        module._ensure_unreleased_notes(changelog)

    changelog.write_text(
        "## [Unreleased]\n\n### Security\n- Hardened validation.\n\n---\n\n## [2.4.0] - 2026-11-18\n",
        encoding="utf-8",
    )
    module._ensure_unreleased_notes(changelog)


def test_bump_version_ignores_version_keys_outside_project_table(
    tmp_path: Path,
) -> None:
    module = _load_bump_module()
    pyproject = tmp_path / "pyproject.toml"
    pyproject.write_text(
        '[tool.custom]\nversion = "0.0.1"\n\n[project]\nname = "luiccian-excel-mcp"\nversion = "2.4.0"\n',
        encoding="utf-8",
    )
    assert module.get_current_version(pyproject) == "2.4.0"
    module._update_pyproject(pyproject, "2.4.1", dry_run=False)
    updated = pyproject.read_text(encoding="utf-8")
    assert 'version = "0.0.1"' in updated
    assert 'version = "2.4.1"' in updated


def test_check_security_policy_validates_active_minor_branch() -> None:
    module = _load_script("check-repository-consistency.py")
    valid_policy = (
        "| Version | Supported |\n"
        "| --- | --- |\n"
        "| 2.4.x | Supported |\n"
        "| 2.0.x - 2.3.x | Unsupported (upgrade to latest 2.4.x release) |\n"
        "| < 2.0.0 | Unsupported |\n"
    )
    assert module.check_security_policy(valid_policy, "2.4.1") == []

    missing_errors = module.check_security_policy(valid_policy, "2.5.0")
    assert missing_errors
    assert "2.5.x" in missing_errors[0]

    unsupported_policy = (
        "| Version | Supported |\n| --- | --- |\n| 2.4.x | Unsupported |\n"
    )
    unsupported_errors = module.check_security_policy(unsupported_policy, "2.4.1")
    assert unsupported_errors
    assert "instead of Supported" in unsupported_errors[0]


def test_bump_files_synchronizes_security_policy(tmp_path: Path) -> None:
    module = _load_bump_module()
    (tmp_path / "pyproject.toml").write_text('version = "2.4.1"\n', encoding="utf-8")
    (tmp_path / "CHANGELOG.md").write_text("## [Unreleased]\n", encoding="utf-8")
    (tmp_path / "manifest.json").write_text(
        json.dumps({"version": "2.4.1"}), encoding="utf-8"
    )
    security = tmp_path / "SECURITY.md"
    initial_policy = (
        "# Security Policy\n\n"
        "| Version | Supported |\n"
        "| --- | --- |\n"
        "| 2.4.x | Supported |\n"
        "| 2.0.x - 2.3.x | Unsupported (upgrade to latest 2.4.x release) |\n"
        "| < 2.0.0 | Unsupported |\n"
    )
    security.write_text(initial_policy, encoding="utf-8")

    # Patch bump keeps 2.4.x table unchanged.
    module.bump_files("2.4.2", tmp_path)
    assert security.read_text(encoding="utf-8") == initial_policy

    # Minor bump promotes 2.5.x and rolls 2.0.x - 2.4.x into unsupported.
    module.bump_files("2.5.0", tmp_path)
    minor_text = security.read_text(encoding="utf-8")
    assert "| 2.5.x | Supported |" in minor_text
    assert (
        "| 2.0.x - 2.4.x | Unsupported (upgrade to latest 2.5.x release) |"
        in minor_text
    )

    # Major bump promotes 3.0.x and marks < 3.0.0 unsupported.
    module.bump_files("3.0.0", tmp_path)
    major_text = security.read_text(encoding="utf-8")
    assert "| 3.0.x | Supported |" in major_text
    assert "| < 3.0.0 | Unsupported |" in major_text
