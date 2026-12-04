# Team operations for the productization candidate

## Install and maintain the local evaluation copies

Use synthetic data for this candidate. Open the Excel workbook delivered through the approved native build or supply channel. Excel runs independently of Python. Apply the organization's Office signing and macro policies. Keep evaluation workbooks and synthetic targets on a confirmed local disk. Shared deployment still requires a canonical Excel installation binding, one writable application session and testing in the intended SMB environment.

For Studio, use the approved interpreter and wheelhouse described in the [quick start](TEAM_QUICK_START.md). Keep the installation and workspace on the local disk. The workspace contains the SQLite WAL, preferences, sets, recovery journals and backups. Use the bootstrap's `--check` for diagnostics. Before a repair or upgrade, stop operations and close Studio, make a consistent workspace backup, verify the new artifact checksums, and use the authorized package instructions. Preserve workspace and log evidence before retrying a failed upgrade.

The target lock is held by a Windows handle during a local write. It coordinates the two editions. A leftover sidecar can remain after normal completion. Allow the program to determine whether the handle is available. For a busy or read-only target, verify who has it open, close your own unrelated copy and retry preflight when the file is available. For a sharing violation, missing installation identity, unverified location, interrupted operation or contradictory metadata, stop and route the issue to the authorized maintainer. Preserve the sidecar and avoid forcing a session closed.

## Respond to a failed or interrupted transfer

1. Preserve the target, application/workspace, lock sidecar, history, journals, backups and receipt. Record the displayed status, transaction ID, edition and version, time with timezone, and whether Excel was open elsewhere.
2. For a completed verified transfer, use the in-product undo action. Review the target and confirm. If the target changed or required evidence is missing, retain both current and backup versions and stop the automated undo.
3. For incomplete work, inspect **History & Recovery** in Studio or `Rapor` and `Gecmis` in Excel. Have an authorized maintainer compare recorded hashes and on-disk state using copies before choosing a recovery action. Verify target bytes and journal outcome before resuming writes.
4. If the audit chain fails verification or logging is denied, capture the diagnostic and route it through the same recovery review. Resolve the underlying access or storage problem before a fresh preflight.

## Audit, backup and access

Keep Excel workbook history and Studio workspace evidence in their own locations. A shared SQLite WAL is outside the design. Use Studio history or Excel `Denetim` for operational counts. Share only sanitized aggregate counts, durations and outcomes with management. Send diagnostic bundles through the approved support channel and review them for user identity, internal file paths and workbook data first.

Assign access using Windows ACLs and the organization's retention schedule. Back up verified workspace and workbook state at a consistent point after operations drain. Keep unresolved journals and their dependent backups together until recovery is verified and the organization permits disposal. Rotate diagnostic output under the retention policy. Audit hash verification detects certain modifications. Retain access controls, backups and review history to support provenance.

## Operator and manager exercise for the independent review

Use the prebuilt synthetic exercise supplied in the review handoff, or have an engineer generate a fresh copy using `python -B verification/fixtures/build_operator_fixture.py <new-local-directory>` from a project venv that has XlsxWriter installed. The source sheet is `Veri` and target sheet is `Ana`. Map matching headers, use `POLNO` as the identifier and `TUTAR` as the amount. For Studio, set the expected currency to `TRY` and use preserve-and-update for the existing target. Set the reporting period to January 2026 for the first source and February 2026 for the recurring source. January contains 3 rows totaling TRY 215.75. February adds 2 rows totaling TRY 155.00. The master is expected to contain 5 rows totaling TRY 370.75 after both appends.

1. On disposable copies, start with the first source and the empty target. Record the edition, version, language, display size and zoom. Time operator interaction separately from preflight and transfer processing. Record clicks, mistaken actions and guidance used.
2. Before transfer, check that the mapped identifiers keep their leading zeros and all intended amount rows participate. Use a saved set on the recurring source and trace the four stages from set activation through receipt. Change a relevant field after preflight and confirm that a fresh preflight is required.
3. Confirm rows and amounts against the synthetic fixture's expectation. Use the receipt or daily undo action and verify restoration. On a separate run, edit the target after transfer and confirm that undo refuses the changed target.
4. As manager, find the transfer, blocked attempt and undo in the audit or history view. Confirm the aggregate rows, outcomes and durations. Review the release gate before distributing evaluation materials. Keep the independent verdict separate from the engineering evidence.
