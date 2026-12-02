# Reconcilia Packaging & Release Engineering (`packaging/`)

Release artifacts, offline Python wheelhouses, and signed Excel distributions are **never** committed to Git.

Target deliverables for Master Prompt II/III (`WP-10`):
- Offline Windows x64 wheelhouse builder + `SHA256SUMS.txt` verification (`Python 3.12–3.15` `abi3`/pure-Python wheels).
- Authenticode VBA code-signing pipeline for corporate `.xlsm` distributions.
- LGPL-3.0-only compliance bundle for `PySide6-Essentials` / `shiboken6` (see `NOTICE.md`).
