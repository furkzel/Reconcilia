# Reconcilia 2.0.0rc4 | Manager briefing

Reconcilia supports recurring monthly Excel-to-Excel actuarial transfers. Excel keeps the familiar four actions and supports native multi-panel operations. Studio provides an offline desktop workflow with saved sets, mapping, preflight, approval and reconciliation. An operator can use either edition independently.

## How to read a transfer result

- A saved set restores the transfer configuration. The operator still checks the current files, period, columns and reconciliation before approval.
- A verified receipt is the operator's confirmation of a completed transfer. Review the number of written rows and available amounts and differences by currency. Investigate blocked or uncertain outcomes before attempting another write.
- Undo reverses an eligible verified transfer. If the target changed or supporting evidence is missing, preserve the current and backup files for authorized recovery.
- Excel `Denetim` and Studio history show operational totals and outcomes. Use sanitized summaries for management review and keep the transaction evidence within its authorized location.

## What the independent review should establish

Have a team member complete the first and recurring synthetic transfer and undo without engineering help. Observe the four stages, whether file or rule changes invalidate preflight, the clarity of the receipt and the visibility of undo. Record interaction time separately from software processing. Ask the operator to explain what they would do if undo refused a changed target. Have a manager find the operation and its outcome in the history.

The release candidate is for controlled local evaluation. The engineering evidence gives the exact candidate commit, artifact hashes and observed gate results. Shared operational use still requires canonical installation binding and authorized multi-host SMB, ACL and disconnect verification. Organizational Excel signing, the authorized native CI runner and approved artifact hosting remain release-stage conditions. Publication authorization is `false`.

For an external portfolio, use only sanitized, authorized material. Keep claims tied to measured synthetic scenarios, exact software versions and actual contributor roles. Business savings and production fitness require their own evidence.
