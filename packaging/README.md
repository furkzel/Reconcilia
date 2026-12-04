# Reconcilia Packaging & Release Engineering (`packaging/`)

Release artifacts, offline Python wheelhouses, and signed Excel distributions are **never** committed to Git.

Target deliverables for Master Prompt II/III (`WP-10`):
- Offline Windows x64 wheelhouse builder and `SHA256SUMS.txt` verification for CPython 3.12 and 3.13.
- Authenticode VBA code-signing pipeline for corporate `.xlsm` distributions.
- LGPL-3.0-only compliance bundle for `PySide6-Essentials` / `shiboken6` (see `NOTICE.md`).

See the [installation guide](../docs/operations/INSTALLATION_USER.md) and [technical distribution runbook](../docs/operations/RC4_DISTRIBUTION.md).
