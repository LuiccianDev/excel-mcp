# Security Policy

## Supported Versions

Security updates and patches are applied to the following versions of `excel-mcp` (PyPI: `luiccian-excel-mcp`):

| Version | Supported          |
| ------- | ------------------ |
| 2.4.x   | Supported          |
| < 2.0.0 | Unsupported        |

---

## Reporting a Vulnerability

We take the security of `excel-mcp` seriously. If you discover a potential vulnerability, please report it responsibly:

1. **Do not create public GitHub issues** for security vulnerabilities.
2. Email the maintainer directly at **luicciandev@gmail.com** with:
   - A detailed description of the vulnerability.
   - Steps or proof-of-concept script to reproduce the issue.
   - The affected version(s) and environment details.
3. You will receive an acknowledgment within 48 hours.
4. We will coordinate a patched release before any public disclosure.

---

## Security Boundaries & Best Practices

- **Allowed Directories (`EXCEL_MCP_DIRS`) & Precedence:**
  The server strictly validates all file operations against permitted root directories using the following precedence:
  1. `EXCEL_MCP_DIRS` (comma-separated list of permitted root directories, highest priority).
  2. `DIRECTORY` (legacy single-directory or comma-separated override when `EXCEL_MCP_DIRS` is unset).
  3. Local default (`~/Documents` when writable or when the working directory is inside `WINDIR`, otherwise `./documents`) **only** when neither `EXCEL_MCP_DIRS` nor `DIRECTORY` is set.
- **Fail-Closed Configuration & Whitelisted Placeholders:**
  - If `EXCEL_MCP_DIRS` or `DIRECTORY` is defined in the environment but contains only empty entries or unexpanded placeholders (such as `${user_config.directory}` or `${user_config:directory}`), directory resolution and server startup fail closed (`ConfigurationError` / access denied) without falling back to `os.getcwd()` or `~/Documents`.
  - `${user_config.<key>}` variable expansion in `MCPExcelConfig` is restricted to the explicit whitelist (`directory`, `log_level`, `max_file_size`). Keys outside this whitelist are rejected without querying arbitrary environment variables.
- **Path Hazard Validation:**
  Attempted path traversals (`../`), symlink escapes, UNC network paths, Windows drive-relative paths without a root separator after the drive letter (for example `C:report.xlsx`), alternate data streams (`:`), null bytes, and reserved Windows device names are rejected before any file is opened.
- **File Size Limits (`MAX_FILE_SIZE` / `EXCEL_MCP_MAX_FILE_SIZE`):**
  Existing workbooks and atomic saves are validated against `FileConfig.max_file_size` (default: 100 MiB, configurable via `EXCEL_MCP_MAX_FILE_SIZE`, `MAX_FILE_SIZE`, or `MCPExcelConfig.max_file_size`). Empty, unexpanded, non-integer, or non-positive configured limits fail closed.
- **Formula Security:**
  All formulas are sanitized and validated against malicious payload injection before application to spreadsheet cells.
- **Trusted Publishing (OIDC):**
  All releases to PyPI use OpenID Connect (OIDC) Trusted Publishing with PEP 740 cryptographic attestation—no static API tokens are stored in repository secrets.
