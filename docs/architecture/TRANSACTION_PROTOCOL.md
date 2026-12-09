# Reconcilia v2.0.1 — Recoverable Transaction & Concurrency Protocol

**Transaction Contract:** `contracts/schemas/transaction_state.schema.json`, `approval_manifest.schema.json`, `recovery_metadata.schema.json`, `audit_event.schema.json`  
Reconcilia uses a recoverable protocol per target. Studio stages a same-volume replacement. Excel coordinates workbook saves and range evidence. An interrupted or indeterminate write requires recovery. Multi-panel transfer can operate on multiple targets, each subject to its own transaction, evidence and lock.

---

## 1. Transaction State Machine (16 States)

```mermaid
stateDiagram-v2
    [*] --> DRAFT
    DRAFT --> PREFLIGHT_RUNNING : Run K01-K28
    PREFLIGHT_RUNNING --> PREFLIGHT_BLOCKED : Any BLOCK / ERROR
    PREFLIGHT_RUNNING --> PREFLIGHT_WARN : Eligible WARN only
    PREFLIGHT_RUNNING --> PREFLIGHT_PASSED : All PASS / justified NA
    PREFLIGHT_WARN --> APPROVED : Explicit override justifications + K16
    PREFLIGHT_PASSED --> APPROVED : Create ApprovalManifest
    APPROVED --> LOCK_ACQUIRED : K26 atomic lock
    APPROVED --> FAILED_SAFE : Lock / K14 TOCTOU fail
    LOCK_ACQUIRED --> BACKUP_VERIFIED : Write & SHA-256 verify backup
    BACKUP_VERIFIED --> STAGING_WRITTEN : Write staged output / target buffer
    STAGING_WRITTEN --> COMMITTING : Commit / os.replace / Save
    COMMITTING --> POST_WRITE_VERIFYING : Execute K07 K13 K24 K30
    COMMITTING --> ROLLBACK_IN_PROGRESS : IO / COM error before commit point
    COMMITTING --> UNCERTAIN_REQUIRES_RECOVERY : Crash / partial save / indeterminate IO
    POST_WRITE_VERIFYING --> COMMITTED_VERIFIED : All post-commit controls PASS
    POST_WRITE_VERIFYING --> ROLLBACK_IN_PROGRESS : Any K07/K13/K24/K30 fails
    ROLLBACK_IN_PROGRESS --> ROLLED_BACK_VERIFIED : Restore verified backup + verify hash
    ROLLBACK_IN_PROGRESS --> UNCERTAIN_REQUIRES_RECOVERY : Rollback fails or diverges
```

### Mandatory Transaction Invariants
1. **No write without `ApprovalManifest` (`K16`)**: Un-run or expired preflight (`PREFLIGHT_BLOCKED` or `DRAFT`) cannot enter `LOCK_ACQUIRED`.
2. **Pre-commit TOCTOU re-check (`K14`)**: Re-hashes all mapped source columns, target pre-state, mapping plan, and policy snapshot inside the lock before mutating target bytes.
3. **Fail-closed locking (`K26`)**. Acquire the exclusive target handle before write and retain it through verification and mandatory audit finalization. A contention or storage error blocks an unlocked write.
4. **Verified completion (`K30`)**. The receipt requires target persistence and verification, with the mandatory audit state recorded. Studio checks byte fingerprints. Excel verifies saved workbooks and target-range evidence.
5. **Expected-output binding (`K24`, Studio).** The expected output (see 2.3) is planned before any write and its fingerprint is part of the `ApprovalManifest`. An approval can authorize only the output it was created for. Approvals expire after 12 hours and are single-use.
6. **Recovery lock-out (`UNCERTAIN_REQUIRES_RECOVERY`)**. Review the durable journal and compare current and saved evidence after an interrupted write. Keep the target unavailable for subsequent transfers while the candidate detects a pending outcome requiring recovery.

---

## 2. Edition-Specific Commit & Rollback Mechanics

### 2.1 Reconcilia Studio (Python Desktop)
- **Journal & Audit Store:** Local SQLite database (`WAL` mode, `synchronous=FULL`) recording `RecoveryMetadata` and hash-chained `AuditEvent` rows.
- **Same-volume commit**
  1. Acquire the Windows exclusive sidecar handle described below. Capture the target fingerprint under the lock.
  2. Copy original target to `<backup_dir>/<tx_id>.bak.xlsx`, `fsync`, verify `backup_sha256 == target_pre_hash`.
  3. Build updated workbook in same directory `<target>.<tx_id>.staging.tmp`, verify K07/K13/K24 on staged file, `fsync` file + directory.
  4. Execute `os.replace(staged_path, target_path)` (atomic rename on local NTFS; crash-safe single-file replacement).
  5. Reopen the persisted target, verify the committed bytes and K07/K13/K24 evidence, finalize the journal, transaction state and chained `COMMIT_VERIFIED` audit event in one SQLite transaction, then release the handle.
- **Rollback**. Verify the current target and backup fingerprints under the lock. Restore the verified backup or remove a verified generated target as appropriate. Confirm resulting bytes before recording verified rollback. If the evidence diverges, follow the recovery path.

### 2.1.1 Expected output and post-write verification (`K24`)

1. **Plan before writing.** Every output cell is planned with its exact Excel representation: mapped source columns, constants, explicit type choices (Text/identifier, Decimal, Date) and transaction-local working-data corrections. The plan carries a fingerprint that is stored in the approval manifest. A correction is bound to the source cell it replaces; if the source cell differs when the plan is re-validated, the correction is rejected, not applied. Corrections are never written to the source file.
2. **Representation rules.** Blank or empty text is stored as a blank cell. Text is stored verbatim; text that begins with `=`, `+`, `-` or `@` is stored as a string with Excel's quote-prefix style flag and is never modified. Numbers are stored in their shortest round-trip decimal form. A value with more than 15 significant digits, or a date earlier than 1900-03-01, cannot be represented exactly as an Excel number or date; preflight reports it and offers Text interpretation, and it is never silently rounded. Date-times are stored to the millisecond. A 1904 date-system workbook receives serials in that system.
3. **Independent read-back.** After the write, the persisted worksheet is parsed by a reader that does not infer types and is separate from the planning code. It compares every written cell (including constants) with the plan; the row count and order; that no extra rows exist; that every pre-existing row is unchanged; and, for an append to an existing workbook, that every package member other than the target worksheet (and the parts that are intentionally patched: styles, `calcChain` removal, expanded table/filter references) is byte-identical (`verify_package`).
4. **`K07` count reconciliation** always runs, with or without an amount column. Amount and breakdown roles are source columns resolved to the target columns that receive them; an unwritten amount role blocks.
5. **Failure path.** A failed check moves the transaction to `ROLLBACK_IN_PROGRESS`. Studio restores the verified backup (or removes the newly generated file) and verifies the result under the lock. It then records a failed receipt: stage, failed checks, outcome of the rollback, and up to 50 locations (cell, column, header, source row, expected vs found kind) with no cell values. The receipt and the recovery journal persist across a restart and report zero committed rows. The approval is consumed and cannot be reused; a corrected attempt needs a new preflight and a new approval.
6. **Errors are typed.** The operator message comes from the structured error kind (locked, permission denied, approval stale, source/target changed, pre-commit blocked, missing recovery evidence, cancelled, warning review, verification failed), never from searching the exception text.

### 2.2 Reconcilia Excel (Standalone VBA)
Excel runs in a native desktop session. The panel workbook owns its recovery journal, `Yedek` ranges and audit sheets.

1. **Pre-write evidence**. Record the recovery state and keep the evidence required to restore the affected range.
2. **Coordinated persistence (`K30`)**. Hold each target's Windows handle through target save, target-range verification and panel audit save. Flag indeterminate save or audit outcomes for recovery.
3. **Locked undo (`GeriAl`)**. Acquire the target lock, recheck written-range evidence, then restore the affected range and verify the result. Retain `Yedek` evidence until the coordinated saves succeed. The Excel range contract and the Studio byte-exact backup contract have different verification boundaries.

---

## 3. Windows target locking and storage

Both editions derive `.<target filename>.reconcilia-v1.lock` in the verified target directory. They use `CreateFileW` with `OPEN_ALWAYS` and share mode zero. The persistent sidecar keeps the same OS coordination identity when Studio replaces the target bytes. Only holding the handle grants access. A file's presence or age never grants ownership. Legacy `.aplock` and `.reconcilia.lock` markers require review before using the target in RC4. The Studio ledger records its transaction lock token. Use the OS to arbitrate access and keep any recovery evidence associated with an interrupted process.

Workbook read-only state, Excel owner files, file sharing violations and target fingerprints help detect external writers. The protocol coordinates Reconcilia clients. An external program can ignore the sidecar and may change an otherwise writable target.

| Location or condition | RC4 disposition |
|---|---|
| Verified local fixed disk | Local transfer and undo under K26. Studio's SQLite WAL and workspace stay local. |
| UNC or mapped network drive | Shared target writes blocked. Canonical installation binding, application-session locking, maintenance drain and multi-host SMB/ACL/disconnect evidence are pending. |
| Known synchronized roots, reparse points or ambiguous file identity | Writes blocked when detected. Evaluate with a confirmed local nonsynchronized copy. |
| URL, read-only target, denied access or conflicting OS lock | Transfers require a saved writable local target. Resolve access and run preflight again. |
| Legacy lock, conflicting hashes or interrupted work | Preserve the files, lock and recovery metadata for authorized review. |
