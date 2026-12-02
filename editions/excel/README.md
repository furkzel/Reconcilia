# Reconcilia Excel (`editions/excel/`)

Standalone native VBA edition of **Reconcilia — Actuarial Data Operations**.

- `src/`: Legacy v1.1 VBA modules (`M01`–`M16`, `Panel.cls`, `Sozluk.cls`, `ThisWorkbook.cls`) migrated intact for traceable reformation in Master Prompt II (`WP-03`–`WP-05`).
- `tools/`: Portable VBA house-rule/lint gates (`source_checks.py`, `vba_lint.py`), Windows Excel COM automation (`xlauto.py`, `build.py`, `export.py`), and E2E/enterprise/benchmark harnesses (`test_e2e.py`, `test_enterprise.py`, `perf.py`).

## Quick Portable Checks

```powershell
python -B editions/excel/tools/build.py --check
$env:PYTHONPATH = "$PWD\editions\excel\tools"
python -B -m unittest test_source_checks test_vba_lint test_karma_model -v
```
