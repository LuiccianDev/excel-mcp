"""Tests for atomic file I/O operations in core/_io.py."""

from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import openpyxl

from excel_mcp.core._io import atomic_save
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


if __name__ == "__main__":
    unittest.main()
