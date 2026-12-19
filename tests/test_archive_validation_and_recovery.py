"""Regression tests for archive validation, error normalization, empty matrices, and dimension-less sheets."""

from __future__ import annotations

from pathlib import Path
import re
from typing import Any
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException
import pytest

from excel_mcp.core._io import workbook_session
from excel_mcp.core.calculations import apply_formula_secure
from excel_mcp.core.data import (
    MAX_USED_RANGE_SCAN_COLS,
    MAX_USED_RANGE_SCAN_ROWS,
    batch_write_matrix,
    read_excel_range,
    resolve_worksheet_dimensions,
    validate_range_in_sheet_operation,
)
from excel_mcp.core.workbook import create_sheet, get_workbook_info
from excel_mcp.exceptions.exception_core import (
    DataError,
    InvalidDataError,
    WorkbookError,
)


def _create_valid_xlsx(path: Path, rows: list[list[Any]] | None = None) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    for row in rows or [["Name", "Score"], ["Alice", 95]]:
        ws.append(row)
    wb.save(path)
    wb.close()
    return path


def _strip_dimension_tag(path: Path) -> Path:
    with zipfile.ZipFile(path, "r") as zin:
        items = [(info, zin.read(info.filename)) for info in zin.infolist()]
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rb"<dimension\b[^>]*/?>", b"", data)
            zout.writestr(info.filename, data)
    return path


@pytest.fixture
def zero_byte_xlsx(tmp_path: Path) -> Path:
    path = tmp_path / "zero_byte.xlsx"
    path.write_bytes(b"")
    return path


@pytest.fixture
def plain_text_xlsx(tmp_path: Path) -> Path:
    path = tmp_path / "plain_text.xlsx"
    path.write_text("this is plain text, not an xlsx archive", encoding="utf-8")
    return path


@pytest.fixture
def truncated_zip_xlsx(tmp_path: Path) -> Path:
    valid = _create_valid_xlsx(tmp_path / "source_for_truncate.xlsx")
    raw = valid.read_bytes()
    path = tmp_path / "truncated.xlsx"
    path.write_bytes(raw[: len(raw) // 2])
    return path


@pytest.fixture
def ole2_encrypted_xlsx(tmp_path: Path) -> Path:
    path = tmp_path / "encrypted_ole2.xlsx"
    path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 512)
    return path


@pytest.fixture
def missing_manifest_xlsx(tmp_path: Path) -> Path:
    path = tmp_path / "missing_manifest.xlsx"
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("readme.txt", b"not an ooxml workbook")
    return path


@pytest.fixture
def malformed_xml_xlsx(tmp_path: Path) -> Path:
    valid = _create_valid_xlsx(tmp_path / "source_for_malformed.xlsx")
    path = tmp_path / "malformed_xml.xlsx"
    with zipfile.ZipFile(valid, "r") as zin:
        items = [(info, zin.read(info.filename)) for info in zin.infolist()]
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            if info.filename == "xl/workbook.xml":
                data = b"<workbook><sheets><sheet></workbook>"
            zout.writestr(info.filename, data)
    return path


@pytest.fixture
def malformed_sheet_xml_xlsx(tmp_path: Path) -> Path:
    valid = _create_valid_xlsx(tmp_path / "source_for_malformed_sheet.xlsx")
    path = tmp_path / "malformed_sheet_xml.xlsx"
    with zipfile.ZipFile(valid, "r") as zin:
        items = [(info, zin.read(info.filename)) for info in zin.infolist()]
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                data = b"<worksheet><sheetData><row></worksheet>"
            zout.writestr(info.filename, data)
    return path


@pytest.fixture
def damaged_workbooks(
    zero_byte_xlsx: Path,
    plain_text_xlsx: Path,
    truncated_zip_xlsx: Path,
    ole2_encrypted_xlsx: Path,
    missing_manifest_xlsx: Path,
    malformed_xml_xlsx: Path,
) -> dict[str, Path]:
    return {
        "zero_byte": zero_byte_xlsx,
        "plain_text": plain_text_xlsx,
        "truncated_zip": truncated_zip_xlsx,
        "ole2_encrypted": ole2_encrypted_xlsx,
        "missing_manifest": missing_manifest_xlsx,
        "malformed_xml": malformed_xml_xlsx,
    }


@pytest.fixture
def dimensionless_xlsx(tmp_path: Path) -> Path:
    path = _create_valid_xlsx(
        tmp_path / "dimensionless.xlsx",
        rows=[["Name", "Score"], ["Alice", 95]],
    )
    return _strip_dimension_tag(path)


@pytest.mark.parametrize(
    "variant",
    [
        "zero_byte",
        "plain_text",
        "truncated_zip",
        "ole2_encrypted",
        "missing_manifest",
        "malformed_xml",
    ],
)
def test_damaged_workbooks_normalized_across_core_operations(
    damaged_workbooks: dict[str, Path], variant: str
) -> None:
    target = damaged_workbooks[variant]

    with pytest.raises(WorkbookError):
        with workbook_session(target, mode="read"):
            pass

    formula_result = apply_formula_secure(target, "Sheet1", "A1", "=1+1")
    assert formula_result["status"] == "error"
    assert formula_result["cell"] == "A1"
    assert formula_result["message"]

    with pytest.raises(WorkbookError):
        batch_write_matrix(str(target), "Sheet1", "A1", [["value"]])

    with pytest.raises(WorkbookError):
        get_workbook_info(target, include_ranges=True)

    with pytest.raises(WorkbookError):
        create_sheet(target, "NewSheet")

    with pytest.raises(DataError):
        read_excel_range(target, "Sheet1", "A1")


def test_malformed_sheet_xml_normalized_on_lazy_read_and_edit(
    malformed_sheet_xml_xlsx: Path,
) -> None:
    formula_result = apply_formula_secure(
        malformed_sheet_xml_xlsx, "Sheet1", "A1", "=1+1"
    )
    assert formula_result["status"] == "error"
    assert formula_result["cell"] == "A1"

    with pytest.raises(WorkbookError):
        batch_write_matrix(str(malformed_sheet_xml_xlsx), "Sheet1", "A1", [["x"]])

    with pytest.raises(DataError):
        read_excel_range(malformed_sheet_xml_xlsx, "Sheet1", "A1")


@pytest.mark.parametrize(
    "raw_exc",
    [
        zipfile.BadZipFile("corrupt zip"),
        KeyError("xl/sharedStrings.xml"),
        ET.ParseError("malformed xml"),
        EOFError("unexpected EOF"),
        InvalidFileException("unsupported format"),
    ],
)
def test_workbook_session_normalizes_load_workbook_exceptions(
    tmp_path: Path, raw_exc: Exception
) -> None:
    valid = _create_valid_xlsx(tmp_path / "valid.xlsx")
    with patch("excel_mcp.core._io.openpyxl.load_workbook", side_effect=raw_exc):
        with pytest.raises(WorkbookError, match="Failed to load workbook"):
            with workbook_session(valid, mode="read"):
                pass


def test_get_workbook_info_reraises_permission_error(tmp_path: Path) -> None:
    valid = _create_valid_xlsx(tmp_path / "perm.xlsx")
    with patch(
        "excel_mcp.core.workbook.workbook_session",
        side_effect=PermissionError("access denied"),
    ):
        with pytest.raises(PermissionError, match="Cannot access"):
            get_workbook_info(valid)


@pytest.mark.parametrize("empty_matrix", [[], [[]], [[], []]])
def test_batch_write_matrix_rejects_empty_matrices_without_modifying_workbook(
    tmp_path: Path, empty_matrix: list[list[Any]]
) -> None:
    target = _create_valid_xlsx(tmp_path / "immutable.xlsx")
    before_bytes = target.read_bytes()

    with pytest.raises(InvalidDataError):
        batch_write_matrix(str(target), "Sheet1", "A1", empty_matrix)

    assert target.read_bytes() == before_bytes


def test_dimensionless_workbook_reports_ranges_and_validates(
    dimensionless_xlsx: Path,
) -> None:
    info = get_workbook_info(dimensionless_xlsx, include_ranges=True)
    assert info["sheets"] == ["Sheet1"]
    assert info["used_ranges"] == {"Sheet1": "A1:B2"}

    valid_res = validate_range_in_sheet_operation(
        str(dimensionless_xlsx), "Sheet1", "A1", "B2"
    )
    assert valid_res["status"] == "success"
    assert valid_res["valid"] is True
    assert valid_res["data_range"] == "A1:B2"
    assert valid_res["data_dimensions"] == {
        "max_row": 2,
        "max_col": 2,
        "max_col_letter": "B",
    }

    oob_res = validate_range_in_sheet_operation(
        str(dimensionless_xlsx), "Sheet1", "A1", "C3"
    )
    assert oob_res["status"] == "error"
    assert "out of bounds" in oob_res["message"]


def test_dimensionless_empty_workbook_returns_no_used_ranges(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Empty"
    path = tmp_path / "empty_dimensionless.xlsx"
    wb.save(path)
    wb.close()
    _strip_dimension_tag(path)

    info = get_workbook_info(path, include_ranges=True)
    assert info["used_ranges"] is None


def test_resolve_worksheet_dimensions_caps_fallback_scan() -> None:
    recorded_kwargs: dict[str, Any] = {}

    class _DimensionlessStub:
        max_row = None
        max_column = None

        def iter_rows(self, **kwargs: Any) -> list[tuple[Any, ...]]:
            recorded_kwargs.update(kwargs)
            return [("A", "B", None), (1, 2, 3)]

    dims = resolve_worksheet_dimensions(_DimensionlessStub())
    assert dims == (2, 3)
    assert recorded_kwargs["max_row"] == MAX_USED_RANGE_SCAN_ROWS
    assert recorded_kwargs["max_col"] == MAX_USED_RANGE_SCAN_COLS
    assert recorded_kwargs["values_only"] is True
