"""Tests for atomic file I/O operations in core/_io.py."""

from __future__ import annotations

import tempfile
import unittest
import zipfile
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
        self.assertEqual(saved_path.resolve(), self.target_file.resolve())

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

    def _seed_existing_workbook(self, marker: str = "Original Content") -> bytes:
        wb = openpyxl.Workbook()
        wb.active["A1"] = marker
        atomic_save(wb, self.target_file)
        wb.close()
        return self.target_file.read_bytes()

    def test_atomic_save_rejects_corrupted_zip_and_preserves_target(self) -> None:
        """Corrupted ZIP output aborts before replacing the destination file."""
        original_bytes = self._seed_existing_workbook()
        wb = openpyxl.Workbook()

        def write_corrupt_zip(dest: object) -> None:
            if hasattr(dest, "write"):
                dest.write(b"not-a-valid-zip-archive")
            else:
                Path(dest).write_bytes(b"not-a-valid-zip-archive")  # type: ignore[arg-type]

        with patch.object(wb, "save", side_effect=write_corrupt_zip):
            with self.assertRaises(ValidationError) as ctx:
                atomic_save(wb, self.target_file)

        self.assertIn("not a valid ZIP archive", str(ctx.exception))
        self.assertEqual(self.target_file.read_bytes(), original_bytes)
        self.assertEqual(list(Path(self.temp_dir.name).glob(".tmp_*")), [])

    def test_atomic_save_rejects_missing_required_ooxml_parts(self) -> None:
        """ZIP archives missing required OOXML package parts are rejected."""
        original_bytes = self._seed_existing_workbook()
        wb = openpyxl.Workbook()

        def write_incomplete_zip(dest: str) -> None:
            with zipfile.ZipFile(dest, "w") as zf:
                zf.writestr("[Content_Types].xml", "<Types/>")

        with patch.object(wb, "save", side_effect=write_incomplete_zip):
            with self.assertRaises(ValidationError) as ctx:
                atomic_save(wb, self.target_file)

        self.assertIn("missing required OOXML parts", str(ctx.exception))
        self.assertEqual(self.target_file.read_bytes(), original_bytes)
        self.assertEqual(list(Path(self.temp_dir.name).glob(".tmp_*")), [])

    def test_atomic_save_rejects_malformed_xml_and_preserves_target(self) -> None:
        """Malformed XML inside the saved archive aborts and cleans up temp files."""
        original_bytes = self._seed_existing_workbook()
        wb = openpyxl.Workbook()

        def write_malformed_xml_zip(dest: str) -> None:
            with zipfile.ZipFile(dest, "w") as zf:
                zf.writestr("[Content_Types].xml", "<Types/>")
                zf.writestr("_rels/.rels", "<Relationships/>")
                zf.writestr("xl/workbook.xml", "<workbook><broken>")
                zf.writestr("xl/_rels/workbook.xml.rels", "<Relationships/>")

        with patch.object(wb, "save", side_effect=write_malformed_xml_zip):
            with self.assertRaises(ValidationError) as ctx:
                atomic_save(wb, self.target_file)

        self.assertIn("malformed XML", str(ctx.exception))
        self.assertEqual(self.target_file.read_bytes(), original_bytes)
        self.assertEqual(list(Path(self.temp_dir.name).glob(".tmp_*")), [])

    def test_atomic_save_rejects_corrupted_crc_member(self) -> None:
        """Corrupted CRC-32 inside an XML or binary ZIP member is rejected."""
        original_bytes = self._seed_existing_workbook()
        wb = openpyxl.Workbook()

        def write_bad_crc_zip(dest: object) -> None:
            buf = Path(self.temp_dir.name) / "_bad_crc_src.xlsx"
            with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_STORED) as zf:
                zf.writestr("[Content_Types].xml", "<Types/>")
                zf.writestr("_rels/.rels", "<Relationships/>")
                zf.writestr("xl/workbook.xml", "<workbook/>")
                zf.writestr("xl/_rels/workbook.xml.rels", "<Relationships/>")
                zf.writestr("xl/media/marker.bin", b"ABCDEFGHIJKLMNOP")
            raw = bytearray(buf.read_bytes())
            marker_pos = raw.find(b"ABCDEFGHIJKLMNOP")
            self.assertGreater(marker_pos, 0)
            raw[marker_pos] ^= 0xFF
            buf.unlink()
            if hasattr(dest, "write"):
                dest.write(raw)  # type: ignore[union-attr]
            else:
                Path(dest).write_bytes(raw)  # type: ignore[arg-type]

        with patch.object(wb, "save", side_effect=write_bad_crc_zip):
            with self.assertRaises(ValidationError) as ctx:
                atomic_save(wb, self.target_file)

        self.assertIn("failed ZIP CRC check for member", str(ctx.exception))
        self.assertEqual(self.target_file.read_bytes(), original_bytes)
        self.assertEqual(list(Path(self.temp_dir.name).glob(".tmp_*")), [])

    def test_atomic_save_rejects_doctype_entity_in_saved_xml(self) -> None:
        """Saved XML containing DOCTYPE/ENTITY declarations is rejected by defusedxml SAX."""
        original_bytes = self._seed_existing_workbook()
        wb = openpyxl.Workbook()

        def write_xxe_zip(dest: str) -> None:
            with zipfile.ZipFile(dest, "w") as zf:
                zf.writestr("[Content_Types].xml", "<Types/>")
                zf.writestr("_rels/.rels", "<Relationships/>")
                zf.writestr(
                    "xl/workbook.xml",
                    '<!DOCTYPE workbook [<!ENTITY xxe "boom">]><workbook>&xxe;</workbook>',
                )
                zf.writestr("xl/_rels/workbook.xml.rels", "<Relationships/>")

        with patch.object(wb, "save", side_effect=write_xxe_zip):
            with self.assertRaises(ValidationError) as ctx:
                atomic_save(wb, self.target_file)

        self.assertIn("malformed XML", str(ctx.exception))
        self.assertEqual(self.target_file.read_bytes(), original_bytes)
        self.assertEqual(list(Path(self.temp_dir.name).glob(".tmp_*")), [])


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
