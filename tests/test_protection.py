"""Tests for excel_protect_sheet."""

from __future__ import annotations

import base64
import hashlib
import struct
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
import pytest

from excel_mcp.tools.compound_tools import excel_format
from excel_mcp.tools.protection_tools import protect_sheet

_MAIN_NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _read_sheet_protection_xml(workbook_path) -> ET.Element | None:
    with zipfile.ZipFile(workbook_path, "r") as zf:
        xml_bytes = zf.read("xl/worksheets/sheet1.xml")
    root = ET.fromstring(xml_bytes)  # noqa: S314 - local test workbook XML
    return root.find("main:sheetProtection", _MAIN_NS)


def _compute_expected_ooxml_hash(
    password: str,
    salt: bytes,
    spin_count: int,
    algo: str = "sha512",
) -> str:
    hash_fn = getattr(hashlib, algo)
    digest = hash_fn(salt + password.encode("utf-16-le")).digest()
    for i in range(spin_count):
        digest = hash_fn(digest + struct.pack("<I", i)).digest()
    return base64.b64encode(digest).decode("ascii")


@pytest.fixture(autouse=True)
def allow_tmp_path(monkeypatch, tmp_path):
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("DIRECTORY", raising=False)


@pytest.fixture
def workbook_path(tmp_path):
    path = tmp_path / "protection.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Value"
    wb.save(path)
    return path


def test_protection_with_password_persists_agile_sha512(workbook_path):
    result = protect_sheet(
        filename=str(workbook_path),
        password="s3cret",
        sheet_name="Data",
    )
    assert result["status"] == "success"
    assert result["data"] == {
        "sheet": "Data",
        "protected": True,
        "password_protected": True,
    }

    protection = openpyxl.load_workbook(workbook_path)["Data"].protection
    assert protection.sheet is True
    # Legacy 16-bit XOR password attribute must not be emitted.
    assert protection.password is None
    assert protection.algorithmName == "SHA-512"
    assert protection.spinCount == 100_000
    assert protection.saltValue is not None
    assert protection.hashValue is not None
    assert protection.hashValue != "s3cret"

    salt = base64.b64decode(protection.saltValue)
    assert len(salt) == 16
    assert protection.hashValue == _compute_expected_ooxml_hash(
        "s3cret", salt, 100_000, "sha512"
    )

    xml_el = _read_sheet_protection_xml(workbook_path)
    assert xml_el is not None
    assert xml_el.attrib.get("algorithmName") == "SHA-512"
    assert xml_el.attrib.get("spinCount") == "100000"
    assert xml_el.attrib.get("saltValue") == protection.saltValue
    assert xml_el.attrib.get("hashValue") == protection.hashValue
    assert "password" not in xml_el.attrib


def test_allow_sort_clears_the_lock(workbook_path):
    result = protect_sheet(
        filename=str(workbook_path),
        allow_sort=True,
        sheet_name="Data",
    )
    assert result["status"] == "success"
    assert result["data"]["password_protected"] is False

    protection = openpyxl.load_workbook(workbook_path)["Data"].protection
    assert protection.sheet is True
    assert protection.sort is False
    # Untouched permissions stay locked by default.
    assert protection.insertRows is True


def test_enabled_false_removes_protection(workbook_path):
    protect_sheet(filename=str(workbook_path), sheet_name="Data")
    assert openpyxl.load_workbook(workbook_path)["Data"].protection.sheet is True

    result = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        sheet_name="Data",
    )
    assert result["status"] == "success"
    assert result["data"] == {
        "sheet": "Data",
        "protected": False,
        "password_protected": False,
    }
    assert openpyxl.load_workbook(workbook_path)["Data"].protection.sheet is False


@pytest.mark.parametrize("bad_password", ["", 1234, True, b"s3cret", ["pw"]])
def test_invalid_password_types_and_empty_string_are_rejected(
    workbook_path, bad_password
):
    result = protect_sheet(
        filename=str(workbook_path),
        password=bad_password,
        sheet_name="Data",
    )
    assert result["status"] == "error"
    assert result["error_type"] == "ValidationError"


def test_unprotect_password_protected_sheet_requires_valid_password(workbook_path):
    protect_sheet(filename=str(workbook_path), password="s3cret", sheet_name="Data")

    missing_pw = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        sheet_name="Data",
    )
    assert missing_pw["status"] == "error"
    assert missing_pw["error_type"] == "ValidationError"

    wrong_pw = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        password="wrong",
        sheet_name="Data",
    )
    assert wrong_pw["status"] == "error"
    assert wrong_pw["error_type"] == "ValidationError"

    # Sheet remains protected with credentials intact.
    protection = openpyxl.load_workbook(workbook_path)["Data"].protection
    assert protection.sheet is True
    assert protection.hashValue is not None


def test_unprotect_with_correct_password_clears_all_agile_attributes(workbook_path):
    protect_sheet(filename=str(workbook_path), password="s3cret", sheet_name="Data")

    result = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        password="s3cret",
        sheet_name="Data",
    )
    assert result["status"] == "success"
    assert result["data"] == {
        "sheet": "Data",
        "protected": False,
        "password_protected": False,
    }

    protection = openpyxl.load_workbook(workbook_path)["Data"].protection
    assert protection.sheet is False
    assert protection.password is None
    assert protection.algorithmName is None
    assert protection.saltValue is None
    assert protection.spinCount is None
    assert protection.hashValue is None

    xml_el = _read_sheet_protection_xml(workbook_path)
    if xml_el is not None:
        for attr in (
            "password",
            "algorithmName",
            "saltValue",
            "spinCount",
            "hashValue",
        ):
            assert attr not in xml_el.attrib


def test_unprotect_with_force_bypasses_password_and_clears_attributes(workbook_path):
    protect_sheet(filename=str(workbook_path), password="s3cret", sheet_name="Data")

    result = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        force=True,
        sheet_name="Data",
    )
    assert result["status"] == "success"
    assert result["data"]["protected"] is False
    assert result["data"]["password_protected"] is False

    protection = openpyxl.load_workbook(workbook_path)["Data"].protection
    assert protection.sheet is False
    assert protection.password is None
    assert protection.algorithmName is None
    assert protection.saltValue is None
    assert protection.spinCount is None
    assert protection.hashValue is None


def test_reenable_with_password_none_preserves_password_and_reports_true(workbook_path):
    protect_sheet(filename=str(workbook_path), password="s3cret", sheet_name="Data")
    original = openpyxl.load_workbook(workbook_path)["Data"].protection
    original_hash = original.hashValue
    original_salt = original.saltValue

    result = protect_sheet(
        filename=str(workbook_path),
        enabled=True,
        password=None,
        allow_sort=True,
        sheet_name="Data",
    )
    assert result["status"] == "success"
    assert result["data"] == {
        "sheet": "Data",
        "protected": True,
        "password_protected": True,
    }

    updated = openpyxl.load_workbook(workbook_path)["Data"].protection
    assert updated.sheet is True
    assert updated.sort is False
    assert updated.hashValue == original_hash
    assert updated.saltValue == original_salt


def test_legacy_xor_protected_sheet_verified_on_unprotect(workbook_path):
    wb = openpyxl.load_workbook(workbook_path)
    ws = wb["Data"]
    ws.protection.sheet = True
    ws.protection.password = "legacy-pw"
    wb.save(workbook_path)

    wrong = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        password="not-legacy-pw",
        sheet_name="Data",
    )
    assert wrong["status"] == "error"
    assert wrong["error_type"] == "ValidationError"

    ok = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        password="legacy-pw",
        sheet_name="Data",
    )
    assert ok["status"] == "success"
    protection = openpyxl.load_workbook(workbook_path)["Data"].protection
    assert protection.sheet is False
    assert protection.password is None


@pytest.mark.parametrize(
    ("algorithm_name", "hashlib_name"),
    [("SHA-256", "sha256"), ("SHA-384", "sha384")],
)
def test_agile_non_sha512_algorithms_verified_on_unprotect(
    workbook_path, algorithm_name, hashlib_name
):
    salt = b"0123456789abcdef"
    spin_count = 1000
    wb = openpyxl.load_workbook(workbook_path)
    ws = wb["Data"]
    ws.protection.sheet = True
    ws.protection.algorithmName = algorithm_name
    ws.protection.saltValue = base64.b64encode(salt).decode("ascii")
    ws.protection.spinCount = spin_count
    ws.protection.hashValue = _compute_expected_ooxml_hash(
        "agile-pw", salt, spin_count, hashlib_name
    )
    wb.save(workbook_path)

    wrong = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        password="wrong",
        sheet_name="Data",
    )
    assert wrong["status"] == "error"

    ok = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        password="agile-pw",
        sheet_name="Data",
    )
    assert ok["status"] == "success"
    protection = openpyxl.load_workbook(workbook_path)["Data"].protection
    assert protection.sheet is False
    assert protection.hashValue is None


def test_unsupported_agile_algorithm_rejected_unless_force(workbook_path):
    salt = b"0123456789abcdef"
    wb = openpyxl.load_workbook(workbook_path)
    ws = wb["Data"]
    ws.protection.sheet = True
    ws.protection.algorithmName = "WHIRLPOOL"
    ws.protection.saltValue = base64.b64encode(salt).decode("ascii")
    ws.protection.spinCount = 100
    ws.protection.hashValue = base64.b64encode(b"\x00" * 64).decode("ascii")
    wb.save(workbook_path)

    rejected = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        password="any",
        sheet_name="Data",
    )
    assert rejected["status"] == "error"
    assert rejected["error_type"] == "ValidationError"
    assert "Unsupported" in rejected["message"]

    forced = protect_sheet(
        filename=str(workbook_path),
        enabled=False,
        force=True,
        sheet_name="Data",
    )
    assert forced["status"] == "success"
    assert openpyxl.load_workbook(workbook_path)["Data"].protection.sheet is False


def test_compound_excel_format_protect_sheet_supports_force(workbook_path):
    protect_sheet(filename=str(workbook_path), password="s3cret", sheet_name="Data")

    result = excel_format(
        action="protect_sheet",
        filename=str(workbook_path),
        params={"enabled": False, "force": True, "sheet_name": "Data"},
    )
    assert result["status"] == "success"
    assert result["data"]["protected"] is False


def test_missing_sheet_is_rejected(workbook_path):
    result = protect_sheet(filename=str(workbook_path), sheet_name="Missing")
    assert result["status"] == "error"
    assert "not found" in result["message"]


def test_missing_filename_is_rejected():
    result = protect_sheet(sheet_name="Data")
    assert result["status"] == "error"


def test_missing_workbook_is_rejected(tmp_path):
    missing = tmp_path / "nope.xlsx"
    result = protect_sheet(filename=str(missing))
    assert result["status"] == "error"
