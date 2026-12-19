"""CLI entrypoint and server construction tests."""

from __future__ import annotations

import importlib
import importlib.metadata
import os
import sys

import pytest

import excel_mcp
import excel_mcp.server as server_module
from excel_mcp import __main__ as cli
from excel_mcp.config import ConfigurationError, config_manager
from excel_mcp.tools.register_tools import normalize_tool_mode


class _FakeServer:
    def run(self, transport: str = "stdio") -> None:
        return None


class _Recorder:
    """Minimal FastMCP stand-in that captures constructor kwargs."""

    captured: dict = {}

    def __init__(self, **kwargs):
        type(self).captured = kwargs

    def tool(self, *args, **kwargs):
        def decorator(fn):
            return fn

        return decorator


def test_main_keeps_stdout_clean(monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["excel-mcp"])
    monkeypatch.setattr(cli, "run_server", lambda: _FakeServer())
    cli.main()
    captured = capsys.readouterr()
    assert captured.out == ""


def test_create_server_reports_package_version(monkeypatch):
    monkeypatch.setattr(server_module, "FastMCP", _Recorder)
    server_module.create_server()
    assert _Recorder.captured["version"] == excel_mcp.__version__
    assert _Recorder.captured["name"] == "excel_mcp"


def test_instructions_omit_legacy_aliases(monkeypatch):
    monkeypatch.setattr(server_module, "FastMCP", _Recorder)
    server_module.create_server()
    instructions = _Recorder.captured["instructions"]
    assert "also registered" not in instructions
    assert "EXCEL_MCP_LEGACY_ALIASES" not in instructions


@pytest.mark.parametrize(
    "extra_args",
    [
        ["server"],
        ["list"],
        ["--tool-mode", "full"],
        ["--path", "x"],
        ["--help"],
    ],
)
def test_main_rejects_any_cli_argument(monkeypatch, capsys, extra_args):
    monkeypatch.setattr(sys, "argv", ["excel-mcp", *extra_args])
    monkeypatch.setattr(cli, "run_server", lambda: _FakeServer())
    with pytest.raises(SystemExit) as exc:
        cli.main()
    assert exc.value.code == 2
    assert "takes no arguments" in capsys.readouterr().err


def test_main_uses_excel_mcp_tools_env(monkeypatch, capsys):
    monkeypatch.setenv("EXCEL_MCP_TOOLS", "full")
    monkeypatch.setattr(sys, "argv", ["excel-mcp"])
    monkeypatch.setattr(cli, "run_server", lambda: _FakeServer())
    cli.main()
    assert normalize_tool_mode(None) == "full"
    assert capsys.readouterr().out == ""


def test_main_rejects_dirs_env_pointing_to_file(monkeypatch, tmp_path):
    original_config = config_manager._config
    original_allowed = os.environ.get("EXCEL_MCP_DIRS")
    try:
        not_a_dir = tmp_path / "file.txt"
        not_a_dir.write_text("x", encoding="utf-8")
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(not_a_dir))
        monkeypatch.setattr(sys, "argv", ["excel-mcp"])
        monkeypatch.setattr(cli, "run_server", lambda: _FakeServer())
        with pytest.raises(SystemExit) as exc:
            cli.main()
        assert exc.value.code != 0
    finally:
        config_manager._config = original_config
        if original_allowed is None:
            os.environ.pop("EXCEL_MCP_DIRS", None)
        else:
            os.environ["EXCEL_MCP_DIRS"] = original_allowed


def test_package_version_fallbacks_when_distribution_metadata_missing(monkeypatch):
    def _fallback_to_excel_mcp(dist_name: str) -> str:
        if dist_name == "luiccian-excel-mcp":
            raise importlib.metadata.PackageNotFoundError(dist_name)
        return "9.9.9-local"

    try:
        monkeypatch.setattr(importlib.metadata, "version", _fallback_to_excel_mcp)
        importlib.reload(excel_mcp)
        assert excel_mcp.__version__ == "9.9.9-local"

        def _always_missing(dist_name: str) -> str:
            raise importlib.metadata.PackageNotFoundError(dist_name)

        monkeypatch.setattr(importlib.metadata, "version", _always_missing)
        importlib.reload(excel_mcp)
        assert excel_mcp.__version__ == "0.0.0+unknown"
    finally:
        monkeypatch.undo()
        importlib.reload(excel_mcp)


def test_validate_and_apply_configuration_uses_valid_excel_mcp_dirs(
    monkeypatch, tmp_path
):
    original_config = config_manager._config
    try:
        docs_dir = tmp_path / "sheets"
        docs_dir.mkdir()
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(docs_dir))
        cli.validate_and_apply_configuration()
        assert config_manager.config.directory == str(docs_dir.resolve())
    finally:
        config_manager._config = original_config


def test_validate_and_apply_configuration_handles_configuration_error(
    monkeypatch, capsys
):
    def _raise_config_error(**_kwargs):
        raise ConfigurationError("bad config")

    monkeypatch.setattr(config_manager, "reload_configuration", _raise_config_error)
    with pytest.raises(SystemExit) as exc:
        cli.validate_and_apply_configuration()
    assert exc.value.code == 1
    assert "Configuration error: bad config" in capsys.readouterr().err


def test_main_handles_keyboard_interrupt_cleanly(monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["excel-mcp"])
    monkeypatch.setattr(cli, "validate_and_apply_configuration", lambda: None)
    monkeypatch.setattr(cli, "run_server", lambda: _FakeServer())

    def _interrupt(_server):
        raise KeyboardInterrupt()

    monkeypatch.setattr(cli, "run_stdio", _interrupt)
    with pytest.raises(SystemExit) as exc:
        cli.main()
    assert exc.value.code == 0
    assert "Server stopped by user." in capsys.readouterr().err


def test_main_handles_configuration_and_unexpected_errors(monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["excel-mcp"])
    monkeypatch.setattr(cli, "validate_and_apply_configuration", lambda: None)

    def _raise_cfg():
        raise ConfigurationError("startup cfg failed")

    monkeypatch.setattr(cli, "run_server", _raise_cfg)
    with pytest.raises(SystemExit) as exc:
        cli.main()
    assert exc.value.code == 1
    assert "Configuration error: startup cfg failed" in capsys.readouterr().err

    def _raise_runtime():
        raise RuntimeError("boom")

    monkeypatch.setattr(cli, "run_server", _raise_runtime)
    with pytest.raises(SystemExit) as exc2:
        cli.main()
    assert exc2.value.code == 1
    assert "Unexpected error starting server: boom" in capsys.readouterr().err
