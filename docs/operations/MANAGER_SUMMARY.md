# Reconcilia v2.0.1 | Manager briefing

Reconcilia supports recurring monthly Excel-to-Excel actuarial transfers. Excel keeps the familiar four actions and supports native multi-panel operations. Studio provides an offline desktop workflow with saved sets, mapping, preflight, approval and reconciliation. An operator can use either edition independently.

## What v2.0.1 changes for operators and reviewers

- **Fewer dead ends.** Problems found by preflight are fixed inside Studio in a Resolution Center: interpret a column (text, decimal, date), correct individual cells for this transfer only, choose a new output file, or write to a new file when the master workbook cannot be updated safely. Corrections are recorded with a reason and the original value, are never written to the source file and are tied to the approval.
- **Cell-by-cell proof.** Before writing, Studio plans exactly what every output cell must contain and binds that plan to the approval. After writing, it re-reads the saved file independently and compares every written cell, the row count and order, the rows that were already there and the untouched parts of the workbook. Any difference rolls the target back automatically and verifiably; the failed receipt lists exact cell locations (no values) and the approval cannot be reused.
- **Clearer outcomes.** The operator sees one of a small set of plain states, for example *Ready to transfer*, *Needs correction*, *Transfer verified*, *Failed, restored and verified* or *Recovery required*.
- **Safer modes.** *Create new workbook* never overwrites an existing file. *Append to existing sheet* only appends below the last row, keeps a verified backup and supports undo.
- **Broader workbook support, still fail-closed.** Charts, pivots, names, comments, links and macros in an existing workbook are kept byte-for-byte and verified. Security and protection risks (signatures, ActiveX, embedded objects, write-reservation, protected target sheet and similar) still block. For a workbook Studio cannot update safely, use the Excel edition or a new output file. See [KNOWN_LIMITATIONS.md](../architecture/KNOWN_LIMITATIONS.md).
- **Upgrade.** An existing 2.0.0 workspace and history are preserved; 2.0.0 ledgers were verified to stay readable and undoable.

## How to read a transfer result

- A saved set restores the transfer configuration. The operator still checks the current files, period, columns and reconciliation before approval.
- A verified receipt is the operator's confirmation of a completed transfer. Review the number of written rows, the verified-cell count and available amounts and differences by currency. Investigate blocked or uncertain outcomes before attempting another write.
- Undo reverses an eligible verified transfer. If the target changed or supporting evidence is missing, preserve the current and backup files for authorized recovery.
- Excel `Denetim` and Studio history show operational totals and outcomes. Use sanitized summaries for management review and keep the transaction evidence within its authorized location.
- Performance (same laptop, see `docs/verification/PERFORMANCE_BENCHMARKS.md` §4): appending 10k rows to an existing workbook takes about 5 s instead of 16 s; creating a new workbook is unchanged; preflight is about 20% slower because every output cell is now planned and later verified exactly.

## What the independent review should establish

Have a team member complete the first and recurring synthetic transfer and undo without engineering help. Observe the four stages, whether file or rule changes invalidate preflight, whether the Resolution Center lets the operator fix a deliberately dirty source without outside help, the clarity of the receipt and the visibility of undo. Record interaction time separately from software processing. Ask the operator to explain what they would do if undo refused a changed target. Have a manager find the operation and its outcome in the history.

Reconcilia v2.0.1 is for controlled local evaluation. Managed-workstation user acceptance testing is **pending** and must be run by an authorized user (procedure in [TEAM_OPERATIONS.md](TEAM_OPERATIONS.md)). The engineering evidence gives the exact commit, artifact hashes and observed gate results. Shared operational use still requires canonical installation binding and authorized multi-host SMB, ACL and disconnect verification. Organizational Excel signing, the authorized native CI runner and approved artifact hosting remain release-stage conditions. Publication authorization remains a decision of the project owner.

For an external portfolio, use only sanitized, authorized material. Keep claims tied to measured synthetic scenarios, exact software versions and actual contributor roles. Business savings and production fitness require their own evidence.
