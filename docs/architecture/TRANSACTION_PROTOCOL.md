# Reconcilia v2.0 — Recoverable Transaction & Concurrency Protocol

**Transaction Contract:** `contracts/schemas/transaction_state.schema.json`, `approval_manifest.schema.json`, `recovery_metadata.schema.json`, `audit_event.schema.json`  
**Honesty Statement:** Neither Excel COM nor standard OS filesystem calls provide general multi-file distributed ACID transactions. Reconcilia v2.0 therefore implements an explicit **single-target recoverable transaction protocol** with durable pre-write journaling, verified staging, atomic same-volume replacement (Studio), coordinated post-save verification (Excel), fail-closed locking, and explicit `UNCERTAIN_REQUIRES_RECOVERY` states.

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
3. **Fail-closed locking (`K26`)**: Lock failure NEVER falls back to unlocked writes. Locks remain held until `COMMITTED_VERIFIED` or `ROLLED_BACK_VERIFIED` completes.
4. **No success before `K30` post-commit verification**: Success UI/toast/audit outcome (`COMMITTED_VERIFIED`) is emitted ONLY after target persistence (`dirty == false`, persisted SHA-256 verified) AND audit persistence succeed.
5. **Uncertain state lock-out (`UNCERTAIN_REQUIRES_RECOVERY`)**: If a crash, power loss, or divergent save occurs during `COMMITTING` or `ROLLBACK_IN_PROGRESS`, the durable journal blocks all subsequent transfers to that `target_identity` until the idempotent Recovery Wizard resolves and verifies target vs backup SHA-256 (`ROLLED_BACK_VERIFIED` or reconciled manual commit).

---

## 2. Edition-Specific Commit & Rollback Mechanics

### 2.1 Reconcilia Studio (Python Desktop)
- **Journal & Audit Store:** Local SQLite database (`WAL` mode, `synchronous=FULL`) recording `RecoveryMetadata` and hash-chained `AuditEvent` rows.
- **Same-Volume Atomic Commit:**
  1. Acquire exclusive OS lockfile `<target>.reconcilia.lock` using `os.open(..., os.O_CREAT | os.O_EXCL | os.O_RDWR)` + Windows `msvcrt.locking` / `LockFileEx` handle lock containing UUID `lock_token`, PID, OS user, hostname, and timestamp.
  2. Copy original target to `<backup_dir>/<tx_id>.bak.xlsx`, `fsync`, verify `backup_sha256 == target_pre_hash`.
  3. Build updated workbook in same directory `<target>.<tx_id>.staging.tmp`, verify K07/K13/K24 on staged file, `fsync` file + directory.
  4. Execute `os.replace(staged_path, target_path)` (atomic rename on local NTFS; crash-safe single-file replacement).
  5. Re-open committed `target_path` read-only (`K30`), verify `target_persisted_sha256` and read-back K07/K13/K24, append `COMMIT_VERIFIED` to SQLite `AuditEvent` chain, then release lock.
- **Rollback:** On any failure at step 3–5, `os.replace(backup_path, target_path)` (or restore from verified backup copy), verify restored SHA-256 == `target_pre_hash`, record `ROLLED_BACK_VERIFIED`.

### 2.2 Reconcilia Excel (Standalone VBA)
Excel runs inside an interactive single-process COM environment where target and panel workbooks may be separate files. To eliminate RT-01 through RT-05:
1. **Durable Pre-Write Journal:** Before any row insert or cell write, write a `RecoveryMetadata` journal record (`.reconcilia-journal/<tx_id>.json` alongside the workbook or inside `Bellek` + local AppData fallback if permitted) and verified backup range/copy (`Yedek` + optional `.bak`).
2. **Coordinated Persistence (`K30`):** Excel edition cannot claim `COMMITTED_VERIFIED` while `targetWb.Saved = False` or `ThisWorkbook.Saved = False`. After in-memory write and read-back K07/K13/K24 pass, Excel executes coordinated `targetWb.Save` and `ThisWorkbook.Save` while holding the `.reconcilia.lock`, then verifies `.Saved = True` and matching persisted state before releasing the lock. If user cancels Save or either Save fails, state transitions to `ROLLBACK_IN_PROGRESS` (restoring `Yedek` and re-verifying) or `UNCERTAIN_REQUIRES_RECOVERY`.
3. **Locked Undo (`GeriAl`):** Undo acquires the exclusive lock (`K26`), hard-blocks (`K29`) if current target SHA-256 != recorded `written_content_hash` (never overridable via `vbYes`), restores verified `Yedek` backup **without clearing `Yedek` until target + `Gecmis` + `ThisWorkbook.Save` succeed**, and verifies restored hash.

---

## 3. Filesystem, Network & Concurrency Support Matrix

| Scenario | Storage Class | Studio Support | Excel Support | Locking & Safety Enforcement |
|---|---|---|---|---|
| **Local NTFS drive (`C:\...`, fixed disk)** | `local_ntfs` | **FULL** (Inspect, Generate, Preserve & Update) | **FULL** | Atomic `O_CREAT\|O_EXCL` lock + `os.replace` atomic commit; full `K26`/`K29`/`K30`. |
| **Corporate SMB / UNC share (`\\server\share\...`)** | `smb_unc` | **RESTRICTED SAFE MODE** (Inspect + Generate to local staging; Preserve & Update only with verified exclusive lock + latency/oplock check) | **RESTRICTED SAFE MODE** | Atomic lockfile required (`K26`); if `os.replace` or lock creation fails or returns `ERROR_SHARING_VIOLATION`, **BLOCK** (fail closed). |
| **OneDrive / SharePoint synced local folder** | `cloud_synced_local` | **INSPECT & GENERATE ONLY** (Write-in-place to synced master **BLOCKED** by default unless user exports to non-synced local copy) | **INSPECT / WARN-OR-BLOCK** | Sync clients create background file locks and silent conflict forks (`-Copy`), breaking `os.replace` and lock exclusivity. Studio blocks in-place target overwrite and offers safe local staging + manual copy. |
| **Cloud HTTP/HTTPS URL (`https://...sharepoint.com/...`)** | `cloud_url` | **BLOCKED** | **BLOCKED** (Read-only Inspect allowed only if explicitly opened; transfers/writes **BLOCKED**) | Sidecar lockfiles and atomic staging are impossible over HTTP URLs (`K26` `BLOCK`). |
| **Read-only file / NTFS ACL deny** | Any | **INSPECT ONLY** | **INSPECT ONLY** | Detected at `K01`/`K26`; all write modes (`Generate` overwrite, `Preserve & Update`, `Aktar`) **BLOCKED**. |
| **Concurrently opened in Excel (`~$...` / sharing violation)** | Any | **INSPECT ONLY** (if readable) | **BLOCKED** for external target if owned by another lock/process | Studio refuses to overwrite a workbook with an active Excel lock (`~$` owner file or OS sharing violation on exclusive handle probe). |
| **Unsaved workbook (`wb.Path == ""`)** | `unsaved` | **NOT APPLICABLE** | **BLOCKED** for transfers | `K01`/`K26` requires saved canonical path + `workbook_guid` before transfer. |
