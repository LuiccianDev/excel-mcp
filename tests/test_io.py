"""Tests for atomic file I/O operations in core/_io.py."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

from excel_mcp.core._io import (
    atomic_save,
    resolve_sheet,
    validate_sheet_name,
    workbook_session,
)
from excel_mcp.exceptions import ValidationError


class TestAtomicSave(unittest.TestCase):
    """Test suite for atomic_save utility."""

    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.target_file = Path(self.temp_dir.name) / "test_wb.xlsx"

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def test_atomic_save_success(self) -> None:
        """Test successful atomic serialization."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "Atomic Write Test"

        saved_path = atomic_save(wb, self.target_file)
        self.assertTrue(saved_path.exists())
        self.assertEqual(saved_path, self.target_file.resolve())

        # Verify no residual temp files
        temp_files = list(Path(self.temp_dir.name).glob(".tmp_*"))
        self.assertEqual(len(temp_files), 0)

        # Verify content
        loaded_wb = openpyxl.load_workbook(saved_path)
        self.assertEqual(loaded_wb.active["A1"].value, "Atomic Write Test")
        loaded_wb.close()

    def test_atomic_save_cleanup_on_failure(self) -> None:
        """Test temp file cleanup when serialization fails."""
        wb = openpyxl.Workbook()

        with patch.object(
            wb, "save", side_effect=OSError("Simulated disk write failure")
        ):
            with self.assertRaises(OSError):
                atomic_save(wb, self.target_file)

        # Destination file should not exist
        self.assertFalse(self.target_file.exists())
        # Temp file should be cleaned up
        temp_files = list(Path(self.temp_dir.name).glob(".tmp_*"))
        self.assertEqual(len(temp_files), 0)


class TestValidateSheetName(unittest.TestCase):
    """Test suite for OOXML sheet name validation rules."""

    def test_rejects_trailing_single_quote(self) -> None:
        for bad_name in ("Data'", "Summary'", "'"):
            with self.subTest(sheet_name=bad_name):
                with self.assertRaises(ValidationError):
                    validate_sheet_name(bad_name)

    def test_rejects_reserved_history_name_case_insensitive(self) -> None:
        for reserved in ("History", "history", "HISTORY", "HiStOrY"):
            with self.subTest(sheet_name=reserved):
                with self.assertRaises(ValidationError):
                    validate_sheet_name(reserved)

    def test_allows_valid_names_with_interior_quote_or_history_substring(self) -> None:
        validate_sheet_name("Q1'25")
        validate_sheet_name("SalesHistory")
        validate_sheet_name("History_2025")

    def test_workbook_session_and_resolve_sheet_reject_invalid_names(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            target = Path(tmp_dir) / "invalid_sheet.xlsx"
            with self.assertRaises(ValidationError):
                with workbook_session(target, mode="create", initial_sheet="Data'"):
                    pass
            self.assertFalse(target.exists())

            with self.assertRaises(ValidationError):
                with workbook_session(target, mode="create", initial_sheet="HiStOrY"):
                    pass
            self.assertFalse(target.exists())

            valid_target = Path(tmp_dir) / "valid_sheet.xlsx"
            with workbook_session(
                valid_target, mode="create", initial_sheet="Main"
            ) as wb:
                with self.assertRaises(ValidationError):
                    resolve_sheet(wb, "Data'", create_if_missing=True)
                with self.assertRaises(ValidationError):
                    resolve_sheet(wb, "History", create_if_missing=True)


if __name__ == "__main__":
    unittest.main()
