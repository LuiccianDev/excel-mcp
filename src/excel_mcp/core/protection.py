"""Worksheet protection for Excel MCP Server.

Turns the "deliver a template, not a scratch file" use case into a single
atomic operation: lock a worksheet, optionally with a password, and grant
explicit exceptions for the actions the recipient still needs.
"""

from __future__ import annotations

import base64
import binascii
import hashlib
import hmac
import secrets
import struct
from typing import Any

from openpyxl.utils.protection import hash_password as _legacy_hash_password
from openpyxl.worksheet.protection import SheetProtection

from excel_mcp.core._io import resolve_sheet, workbook_session
from excel_mcp.exceptions import ValidationError

_AGILE_ALGORITHM_NAME = "SHA-512"
_AGILE_SALT_BYTES = 16
_AGILE_SPIN_COUNT = 100_000
_MAX_VERIFICATION_SPIN_COUNT = 10_000_000

_OOXML_HASH_ALGORITHMS: dict[str, str] = {
    "SHA-512": "sha512",
    "SHA512": "sha512",
    "SHA-384": "sha384",
    "SHA384": "sha384",
    "SHA-256": "sha256",
    "SHA256": "sha256",
    "SHA-1": "sha1",
    "SHA1": "sha1",
    "MD5": "md5",
}


def _validate_password(password: str | None) -> None:
    """Validate that an optional password is a non-empty string."""
    if password is None:
        return
    if not isinstance(password, str):
        raise ValidationError("Password must be a string or None.")
    if password == "":
        raise ValidationError("Password cannot be an empty string.")


def _has_password_protection(protection: SheetProtection) -> bool:
    """Return True if the worksheet has either Agile or legacy password credentials."""
    return bool(protection.hashValue or protection.password)


def _resolve_hashlib_algorithm(algorithm_name: str | None) -> str:
    """Map an OOXML algorithmName to a hashlib algorithm identifier."""
    if not algorithm_name or not isinstance(algorithm_name, str):
        raise ValidationError(
            "Worksheet protection hash algorithm is missing. "
            "Pass force=True to bypass password verification."
        )
    normalized = algorithm_name.strip().upper()
    hashlib_name = _OOXML_HASH_ALGORITHMS.get(normalized)
    if hashlib_name is None:
        raise ValidationError(
            f"Unsupported worksheet protection hash algorithm: {algorithm_name!r}. "
            "Pass force=True to bypass password verification."
        )
    return hashlib_name


def _compute_ooxml_hash(
    password: str,
    salt: bytes,
    spin_count: int,
    hashlib_algorithm: str,
) -> bytes:
    """Compute an OOXML sheetProtection hash per ISO/IEC 29500-1 §18.3.1.85."""
    hash_fn = getattr(hashlib, hashlib_algorithm)
    digest: bytes = hash_fn(salt + password.encode("utf-16-le")).digest()
    pack_uint32 = struct.Struct("<I").pack
    for iteration in range(spin_count):
        digest = hash_fn(digest + pack_uint32(iteration)).digest()
    return digest


def _apply_agile_protection(protection: SheetProtection, password: str) -> None:
    """Apply OOXML Agile SHA-512 sheet protection and clear any legacy XOR hash."""
    salt = secrets.token_bytes(_AGILE_SALT_BYTES)
    digest = _compute_ooxml_hash(password, salt, _AGILE_SPIN_COUNT, "sha512")

    # Clear legacy 16-bit XOR password attribute so openpyxl omits password="...".
    protection.set_password(None, already_hashed=True)
    protection.algorithmName = _AGILE_ALGORITHM_NAME
    protection.saltValue = base64.b64encode(salt).decode("ascii")
    protection.spinCount = _AGILE_SPIN_COUNT
    protection.hashValue = base64.b64encode(digest).decode("ascii")


def _clear_protection_credentials(protection: SheetProtection) -> None:
    """Clear both legacy and Agile OOXML protection attributes and disable protection."""
    # ``set_password`` re-enables protection as a side effect, so clear credentials
    # first and disable the sheet afterwards.
    protection.set_password(None, already_hashed=True)
    protection.algorithmName = None
    protection.saltValue = None
    protection.spinCount = None
    protection.hashValue = None
    protection.disable()


def _verify_protection_password(
    protection: SheetProtection,
    password: str | None,
) -> None:
    """Verify ``password`` against Agile OOXML or legacy XOR worksheet credentials."""
    if password is None:
        raise ValidationError(
            "Worksheet is password-protected. Provide the current password "
            "or pass force=True to unprotect."
        )

    if protection.hashValue:
        hashlib_algo = _resolve_hashlib_algorithm(protection.algorithmName)
        spin_count = 0 if protection.spinCount is None else protection.spinCount
        if (
            not isinstance(spin_count, int)
            or isinstance(spin_count, bool)
            or spin_count < 0
            or spin_count > _MAX_VERIFICATION_SPIN_COUNT
        ):
            raise ValidationError(
                f"Invalid worksheet protection spinCount: {spin_count!r}. "
                "Pass force=True to bypass password verification."
            )
        try:
            salt = (
                b""
                if protection.saltValue is None
                else base64.b64decode(protection.saltValue, validate=True)
            )
            expected_hash = base64.b64decode(protection.hashValue, validate=True)
        except (binascii.Error, ValueError) as exc:
            raise ValidationError(
                "Corrupted worksheet protection hash or salt. "
                "Pass force=True to bypass password verification."
            ) from exc

        computed_hash = _compute_ooxml_hash(password, salt, spin_count, hashlib_algo)
        if not hmac.compare_digest(computed_hash, expected_hash):
            raise ValidationError("Invalid password for protected worksheet.")
        return

    if protection.password:
        expected_legacy = str(protection.password).strip().upper().zfill(4)
        computed_legacy = _legacy_hash_password(password).upper().zfill(4)
        if not hmac.compare_digest(computed_legacy, expected_legacy):
            raise ValidationError("Invalid password for protected worksheet.")


def protect_sheet(
    filename: str,
    enabled: bool = True,
    password: str | None = None,
    sheet_name: str | None = None,
    force: bool = False,
    allow_select_locked_cells: bool = True,
    allow_select_unlocked_cells: bool = True,
    allow_format_cells: bool = False,
    allow_format_columns: bool = False,
    allow_format_rows: bool = False,
    allow_insert_columns: bool = False,
    allow_insert_rows: bool = False,
    allow_insert_hyperlinks: bool = False,
    allow_delete_columns: bool = False,
    allow_delete_rows: bool = False,
    allow_sort: bool = False,
    allow_auto_filter: bool = False,
    allow_pivot_tables: bool = False,
    allow_edit_objects: bool = False,
    allow_edit_scenarios: bool = False,
) -> dict[str, Any]:
    """Enable or remove worksheet protection.

    openpyxl's :class:`~openpyxl.worksheet.protection.SheetProtection` flags mean
    "this action is locked", so every ``allow_*`` parameter is stored as the
    negation of its attribute. Passwords are stored using OOXML Agile Protection
    (SHA-512 with a 16-byte cryptographic salt and 100,000 spin iterations); the
    plaintext is never written to the file.

    Args:
        filename: Path to the target .xlsx file.
        enabled: True to protect the sheet, False to remove existing protection.
        password: Optional password used to protect or verify unprotection.
        sheet_name: Target sheet name (defaults to the active sheet).
        force: When ``enabled=False``, bypass password verification on a
            password-protected sheet.
        allow_select_locked_cells: Allow selecting locked cells while protected.
        allow_select_unlocked_cells: Allow selecting unlocked cells while protected.
        allow_format_cells: Allow formatting cells.
        allow_format_columns: Allow formatting columns.
        allow_format_rows: Allow formatting rows.
        allow_insert_columns: Allow inserting columns.
        allow_insert_rows: Allow inserting rows.
        allow_insert_hyperlinks: Allow inserting hyperlinks.
        allow_delete_columns: Allow deleting columns.
        allow_delete_rows: Allow deleting rows.
        allow_sort: Allow sorting.
        allow_auto_filter: Allow using autofilters.
        allow_pivot_tables: Allow creating or refreshing pivot tables.
        allow_edit_objects: Allow editing embedded objects.
        allow_edit_scenarios: Allow editing scenarios.

    Returns:
        Summary dictionary describing the resulting protection state.

    Raises:
        FileNotFoundError: If the workbook does not exist.
        SheetNotFoundError: If ``sheet_name`` is not present.
        ValidationError: If ``password`` has an invalid type/value or fails
            verification when unprotecting a password-protected sheet.
    """
    _validate_password(password)

    with workbook_session(filename, mode="edit") as wb:
        ws = resolve_sheet(wb, sheet_name)
        protection = ws.protection

        if not enabled:
            if protection.sheet and _has_password_protection(protection) and not force:
                _verify_protection_password(protection, password)
            _clear_protection_credentials(protection)
        else:
            protection.sheet = True
            if password is not None:
                _apply_agile_protection(protection, password)

            # openpyxl attributes are "locked" flags: allowed == not locked.
            protection.formatCells = not allow_format_cells
            protection.formatColumns = not allow_format_columns
            protection.formatRows = not allow_format_rows
            protection.insertColumns = not allow_insert_columns
            protection.insertRows = not allow_insert_rows
            protection.insertHyperlinks = not allow_insert_hyperlinks
            protection.deleteColumns = not allow_delete_columns
            protection.deleteRows = not allow_delete_rows
            protection.sort = not allow_sort
            protection.autoFilter = not allow_auto_filter
            protection.pivotTables = not allow_pivot_tables
            protection.objects = not allow_edit_objects
            protection.scenarios = not allow_edit_scenarios
            protection.selectLockedCells = not allow_select_locked_cells
            protection.selectUnlockedCells = not allow_select_unlocked_cells

        title = ws.title
        is_protected = bool(protection.sheet)
        is_password_protected = bool(
            protection.sheet and _has_password_protection(protection)
        )

    return {
        "sheet": title,
        "protected": is_protected,
        "password_protected": is_password_protected,
    }
