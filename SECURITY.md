# Security Policy

## Supported Versions

Security updates and patches are applied to the following versions of `excel-mcp` (PyPI: `luiccian-excel-mcp`):

| Version | Supported |
| --- | --- |
| 2.4.x | Supported |
| 2.0.x - 2.3.x | Unsupported (upgrade to latest 2.4.x release) |
| < 2.0.0 | Unsupported |

---

## Reporting a Vulnerability

We take the security of `excel-mcp` seriously. If you discover a potential vulnerability, please report it responsibly:

1. **Do not create public GitHub issues** for security vulnerabilities.
2. **Primary channel — GitHub Private Vulnerability Reporting:**
   Submit a confidential security advisory directly through GitHub at **https://github.com/LuiccianDev/excel-mcp/security/advisories/new** (`Security` -> `Advisories` -> `Report a vulnerability`).
3. **Fallback channel — Direct Email:**
   If GitHub Private Vulnerability Reporting is unavailable, email the maintainer directly at **luicciandev@gmail.com**.

Please include the following details in every report:
- A detailed description of the vulnerability and its potential impact.
- Steps or proof-of-concept script to reproduce the issue.
- The affected version(s) and environment details.

> [!NOTE]
> Enabling the GitHub Private Vulnerability Reporting toggle in repository settings is an administrative action performed by the repository owner on GitHub. If the advisory form is not yet enabled, use the fallback email channel above.

### Response & Coordinated Disclosure SLA

| Stage | Target Timeframe |
| --- | --- |
| Initial acknowledgment | Within 48 hours |
| Triage and severity assessment | Within 5 business days |
| Target remediation (Critical / High) | Within 14 days |
| Target remediation (Medium / Low) | Within 30 days |
| Coordinated public disclosure | Upon patched release (maximum 90-day window) |

We will coordinate a patched release and advisory publication with the reporter before any public disclosure.

---

## Security Boundaries & Best Practices

- **Allowed Directories (`EXCEL_MCP_DIRS`):**
  The server strictly validates all file operations against permitted directories configured in `EXCEL_MCP_DIRS`. Attempted path traversals (`../`) or operations outside permitted roots are rejected.
- **Formula Security:**
  All formulas are sanitized and validated against malicious payload injection before application to spreadsheet cells.
- **Trusted Publishing (OIDC):**
  All releases to PyPI use OpenID Connect (OIDC) Trusted Publishing with PEP 740 cryptographic attestation—no static API tokens are stored in repository secrets.
