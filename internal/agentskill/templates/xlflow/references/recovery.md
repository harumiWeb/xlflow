# Workbook Recovery Reference

Load this reference whenever a command returns a recovery-required error or
top-level `recovery.required=true`.

## Fail Closed

Recovery means xlflow cannot safely determine the outcome of a prior workbook
operation. Stop normal workbook work immediately.

- Do not retry the failed operation, add a wait option, or start another
  workbook-bound command.
- Do not save the quarantined workbook or assume that a free workbook lock makes
  it safe.
- Read the structured recovery metadata and follow its suggested actions.

## Recovery Workflow

1. Inspect recovery metadata with `xlflow status --json` on Windows. From WSL,
   use `xlflow status --wsl --json` for Windows recovery, even if individual
   previous commands used `--wsl` without setting `XLFLOW_WSL=1`.
2. If a common marker remains, do not first try session stop or process cleanup.
   Keep quarantine intact and manually stop the affected Excel process and all
   writers for this resource on both hosts. For an external user-owned session,
   ask the user to close it without saving; do not discard it automatically.
   Include automatic retries, commands holding shared reader leases and writers sharing source-tree ancestor lease
   keys in this stop. Locate the exact marker using the busy error or cleanup
   warning: status reports `common_marker` only with an Excel recovery record,
   and never includes the owner token. A busy path may identify a `readers`
   directory; inspect its individual owner files, never delete that directory.
   For complete JSON, inspect `key` and `token` and confirm the canonical
   resource and owner. A crash between create-new and JSON publication can leave
   empty or incomplete files without usable fields. Preserve the exact path,
   contents and failure output. Independently verify the canonical resource,
   scope and matching key directory using the supported drive mapping and the
   failed operation's diagnostics; a filename alone is insufficient. Confirm
   every writer sharing that key is stopped on both hosts before treating that
   exact incomplete file as orphaned. If resource identity or stopped ownership
   cannot be established, retain it and escalate; never invent a token or infer
   ownership from PID, age or an empty file. Remove only individually confirmed
   orphan owner files offline. Preserve namespace, resource-key and reader
   directories, unrelated files and live owners; never recursively delete or
   replace them. Keep all affected writers stopped through steps 6-8, even after
   removing the common markers. Then continue at step 6.
3. With no retained common marker, stop an xlflow-managed session with
   `xlflow session stop --discard --json` (from WSL, add `--wsl`). Never save
   uncertain unsaved state.
4. If the affected PID remains, use `xlflow process cleanup <pid> --json`
   (from WSL, add `--wsl`) only for that affected process and confirm termination.
   Workbook admission protects this action only when a recovery record matches
   the PID. Without a matching record, a common marker does not block it.
5. For an external user-owned session, ask the user to close it in Excel without
   saving. Do not close, discard, or save that workbook automatically.
6. After the affected process has stopped and common orphan cleanup is complete,
   run `xlflow recovery clear --json` on Windows or
   `xlflow recovery clear --wsl --json` from WSL. Keep recovery metadata when
   verification fails; a local WSL clear does not clear Windows metadata.
7. Use `recovery clear --force` only after manual Excel recovery is complete and the
   user explicitly accepts that it removes xlflow's marker without stopping VBA,
   closing Excel, discarding changes, proving safety,
   or bypass common markers. From WSL, add `--wsl` for Windows recovery.
8. Verify with `xlflow status --json` on Windows or
   `xlflow status --wsl --json` from WSL. Status does not enumerate all common
   markers; re-inspect the exact affected marker locations offline as well.
   Resume writers only after common orphan cleanup and Excel recovery
   verification both complete. If verification fails, keep writers stopped.

## Process Cleanup Boundaries

Use process cleanup only for the affected process or an explicitly selected safe
cleanup mode. `xlflow process cleanup --all` can terminate every local Excel
process, including workbooks with unsaved work; require explicit user direction
before using it.

If recovery metadata cannot be published or checked, continue to treat the
workbook as unsafe. Stop or have the user close Excel manually before any further
workbook operation.

## After Recovery

Re-orient after recovery: establish source authority again, start or attach a
fresh session as appropriate, and repeat the normal proof loop. Do not assume
that source, disk, or live workbook state survived the interrupted operation.

`process cleanup <pid>` acquires workbook/common admission only when a recovery
record matches that PID. Without a matching record, a common owner marker does
not block the process action; do not rely on it to protect unsaved work.
Manually stop the recorded affected Excel process first, without removing the
common quarantine. Only after all affected writers stop may confirmed orphan
tokens be removed offline. Do not use another host's PID to infer token ownership.
