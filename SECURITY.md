# Security Policy & Trust Boundaries

## 1. Offline & Data Residency Guarantees

- Reconcilia operates **100% locally / offline** on Windows workstations.
- Neither **Reconcilia Excel** nor **Reconcilia Studio** transmits financial workbooks, customer records, telemetry, or diagnostics over the network.
- No external AI APIs or cloud services are used at runtime.

## 2. Threat Model & Trust Boundaries

### Reconcilia Excel (Client-Side VBA Edition)
- Excel worksheet protection (`UserInterfaceOnly:=True`) prevents accidental edits only; it is **not** a cryptographic access-control boundary against a local user with write access to the `.xlsm` file.
- `Environ$("USERNAME")` and `COMPUTERNAME` are informational audit metadata, not cryptographic non-repudiation.
- To mitigate tampering and accidental divergence, v2.0 introduces `SHA-256` content hashing, hash-chained `AuditEvent` records, strict `K28` policy bounds, and `K30` post-save verification.

### Reconcilia Studio (Offline Python Desktop)
- SQLite `WAL` audit journals and `RecoveryMetadata` records protect against crashes, partial writes, and accidental data divergence.
- `K17` fails closed whenever target `.xlsx` workbooks contain macros, pivot tables, charts, slicers, PowerQuery connections, or external links so `Preserve & Update` never silently strips workbook objects.

## 3. Formula Injection & External-Link Defenses (`K21`)

- All text writes neutralize leading `=`, `+`, `-`, `@` triggers—including strings preceded by spaces, tabs (`\t`), `CR`, `LF`, or non-breaking spaces (`U+00A0`)—and enforce explicit text formatting (`@`).
- Workbook open paths disable automatic link updates (`UpdateLinks:=0`).
- Restricted formula transfer mode blocks DDE payloads (`=cmd|`, `=EXEC`), `WEBSERVICE`, `FILTERXML`, and external workbook references (`[...].xls*`).

## 4. Corporate Deployment & Macro Security

- Reconcilia **never** recommends disabling Excel macro protections, endpoint protection, or Windows Mark-of-the-Web (MOTW) controls.
- Corporate distribution of `.xlsm` builds MUST use organizationally trusted **Authenticode code-signing certificates** and IT-managed Trusted Locations.

## 5. Reporting Security Issues

Do not publish sensitive workbooks, credentials, or personal data in public issue trackers. Report suspected security vulnerabilities privately to the repository owner / internal security engineering contact designated for your deployment.
