# Team operations — Reconcilia v2.0.1

## Install and maintain the local evaluation copies

Use synthetic or non-production data until managed-workstation acceptance testing has been completed (see below). Open the Excel workbook delivered through the approved native build or supply channel. Excel runs independently of Python. Apply the organization's Office signing and macro policies. Keep evaluation workbooks and synthetic targets on a confirmed local disk. Shared deployment still requires a canonical Excel installation binding, one writable application session and testing in the intended SMB environment.

For Studio, use the approved interpreter and wheelhouse described in the [quick start](TEAM_QUICK_START.md). Keep the installation and workspace on the local disk. The workspace contains the SQLite WAL, preferences, sets, recovery journals and backups. Use the bootstrap's `--check` for diagnostics. Before a repair or upgrade, stop operations and close Studio, make a consistent workspace backup, verify the new artifact checksums, and use the authorized package instructions. Preserve workspace and log evidence before retrying a failed upgrade.

The target lock is held by a Windows handle during a local write. It coordinates the two editions. A leftover sidecar can remain after normal completion. Allow the program to determine whether the handle is available. For a busy or read-only target, verify who has it open, close your own unrelated copy and retry preflight when the file is available. For a sharing violation, missing installation identity, unverified location, interrupted operation or contradictory metadata, stop and route the issue to the authorized maintainer. Preserve the sidecar and avoid forcing a session closed.

## Respond to a failed or interrupted transfer

1. Preserve the target, application/workspace, lock sidecar, history, journals, backups and receipt. Record the displayed status, transaction ID, edition and version, time with timezone, and whether Excel was open elsewhere.
2. A transfer whose post-write verification failed (`K24`, `K07`, `K13` or `K30`) is rolled back automatically and the rollback is verified. The failed receipt shows the failed stage, the target state (restored, or new file removed), zero committed rows and up to 50 exact locations (cell, column, header, source row, expected vs found kind) without values; it survives a restart and is included in the report. The approval is consumed and cannot be reused. Fix the cause (for example, interpret a column as text or correct the cells in the Resolution Center) and run a new preflight; do not retry the old approval. If the receipt says *Recovery required* instead, stop and treat the case as an incomplete write (step 3).
3. For a completed verified transfer, use the in-product undo action. Review the target and confirm. If the target changed or required evidence is missing, retain both current and backup versions and stop the automated undo.
4. For incomplete work, inspect **History & Recovery** in Studio or `Rapor` and `Gecmis` in Excel. Have an authorized maintainer compare recorded hashes and on-disk state using copies before choosing a recovery action. Verify target bytes and journal outcome before resuming writes.
5. If the audit chain fails verification or logging is denied, capture the diagnostic and route it through the same recovery review. Resolve the underlying access or storage problem before a fresh preflight.

## Audit, backup and access

Keep Excel workbook history and Studio workspace evidence in their own locations. A shared SQLite WAL is outside the design. Use Studio history or Excel `Denetim` for operational counts. Share only sanitized aggregate counts, durations and outcomes with management. Send diagnostic bundles through the approved support channel and review them for user identity, internal file paths and workbook data first.

Assign access using Windows ACLs and the organization's retention schedule. Back up verified workspace and workbook state at a consistent point after operations drain. Keep unresolved journals and their dependent backups together until recovery is verified and the organization permits disposal. Rotate diagnostic output under the retention policy. Audit hash verification detects certain modifications. Retain access controls, backups and review history to support provenance.

## Operator and manager exercise for the independent review

Use the prebuilt synthetic exercise supplied in the review handoff, or have an engineer generate a fresh copy using `python -B verification/fixtures/build_operator_fixture.py <new-local-directory>` from a project venv that has XlsxWriter installed. The source sheet is `Veri` and target sheet is `Ana`. Map matching headers, use `POLNO` as the identifier and `TUTAR` as the amount. For Studio, set the expected currency to `TRY` and use *Append to existing sheet* for the existing target. Set the reporting period to January 2026 for the first source and February 2026 for the recurring source. January contains 3 rows totaling TRY 215.75. February adds 2 rows totaling TRY 155.00. The master is expected to contain 5 rows totaling TRY 370.75 after both appends.

1. On disposable copies, start with the first source and the empty target. Record the edition, version, language, display size and zoom. Time operator interaction separately from preflight and transfer processing. Record clicks, mistaken actions and guidance used.
2. Before transfer, check that the mapped identifiers keep their leading zeros and all intended amount rows participate. Use a saved set on the recurring source and trace the four stages from set activation through receipt. Change a relevant field after preflight and confirm that a fresh preflight is required.
3. Confirm rows and amounts against the synthetic fixture's expectation. Use the receipt or daily undo action and verify restoration. On a separate run, edit the target after transfer and confirm that undo refuses the changed target.
4. As manager, find the transfer, blocked attempt and undo in the audit or history view. Confirm the aggregate rows, outcomes and durations. Review the release gate before distributing evaluation materials. Keep the independent verdict separate from the engineering evidence.

## Managed-workstation user acceptance test (pending)

Reconcilia v2.0.1 has not yet been accepted on a managed workstation. This test must be run by an authorized user (or administrator) under the organization's change process; it is not part of the engineering evidence. Use synthetic data or a non-production copy of a master workbook, never the live master.

1. Install or upgrade Studio from the verified 2.0.1 archives as described in [INSTALLATION_USER.md](INSTALLATION_USER.md) and confirm the launcher starts without administrator rights.
2. Select a synthetic source and a non-production copy of the target workbook. Note the file hashes of both before starting (`Get-FileHash`).
3. In Studio, work through *Files & sheets* and *Mapping*, then run preflight. Resolve every issue in the Resolution Center (interpret a column, correct a cell, choose a new output file) and run preflight once more.
4. Approve and transfer. Open the receipt and the exported report (TXT, CSV or XLSX); confirm rows, totals, verified cells and that corrections list original and new values.
5. Undo the transfer and confirm the target matches its starting hash. Confirm that the source file hash never changed at any step, including after working-data corrections.
6. Record the Studio and Python versions, the outcome of each step and any blocked or confusing message, and hand the record to the maintainer. Do not paste workbook contents into tickets.
