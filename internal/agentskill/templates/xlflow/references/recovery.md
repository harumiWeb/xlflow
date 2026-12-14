# Workbook Recovery Reference

Load this reference whenever a command returns a recovery-required error or
top-level `recovery.required=true`, common-lease contention after a crash, or a
`coordination_cleanup_failed` warning.

## Fail Closed

Recovery means xlflow cannot safely determine the outcome of a prior workbook
operation. Stop normal workbook work immediately.

- Do not retry the failed operation, add a wait option, or start another
  workbook-bound command.
- Do not save the quarantined workbook or assume that a free workbook lock makes
  it safe.
- Read the structured recovery metadata and follow its suggested actions.

## Recovery Workflow

1. Preserve the failed invocation, effective project/configuration, path overrides
   and diagnostics. Determine whether Excel recovery applies. Before any Excel
   recovery cleanup, compare every actually affected workbook identity (including
   `--input`, output and save-as overrides) with the original project's configured
   `excel.path`. Current `status` and `recovery clear` select only `excel.path`;
   neither accepts `--input` or a workbook argument. `--wsl` selects the host,
   not a different workbook. If any affected Excel recovery target differs,
   stop affected operations, retain all quarantine and escalate before cleanup
   or clear. Do not silently edit config, switch projects/accounts, or force-clear
   the configured workbook as a substitute. There is no direct recovery-target
   override in this CLI. For example, after `run --input Other.xlsm` fails with
   Book configured, Book's clear status cannot verify Other. Only after matching
   the actual target to the configured canonical workbook, inspect
   `xlflow status --json` on Windows or `xlflow status --wsl --json` from WSL,
   under the same Windows account and original project/configuration/workbook
   that performed the operation, preserving any state-directory override.
   Another account/project may show no record while the actual record remains.
   A local Linux status leaves Windows recovery unprobed; it cannot establish
   file-only history. If history or recovery state is uncertain, retain the
   quarantine and escalate.
2. If common markers may remain, do not first try session stop or process cleanup.
   Stop all participating operations for the affected resources on both hosts,
   including automatic retries, shared readers and operations sharing ancestor
   keys. If Excel was involved, manually stop its affected process while
   quarantine stays intact.
   For an external user-owned session, ask the owner to close it without saving
   uncertain state; never discard it automatically. Follow the complete inventory and cleanup
   procedure below, then continue at step 4. Keep operations stopped throughout.
3. For Excel recovery with no retained common marker, stop a managed session with
   `xlflow session stop --discard --json` (from WSL, add `--wsl`). If its affected
   PID remains, use `xlflow process cleanup <pid> --json` (from WSL, add `--wsl`)
   only for that process and confirm termination. Admission protects this action
   only when a recovery record matches that PID. Without a matching record, a
   common marker does not block it. Ask the owner to close an external session
   without saving; never close, discard or save it automatically.
4. For a known file-only operation with no applicable Excel recovery record,
   Excel recovery is not applicable. After complete common-orphan cleanup and
   reinspection of every inventory key, file workflows may resume. Windows
   interop, `recovery clear --wsl` and `status --wsl` are not required. Do not
   choose this branch merely because `common_marker` is absent or Windows state
   is unprobed. For an Excel recovery record, continue below and keep stopped.
5. After the affected Excel process has stopped and all confirmed common orphans
   have been handled, run `xlflow recovery clear --json` on Windows or
   `xlflow recovery clear --wsl --json` from WSL. Use the same Windows account
   and original project/configuration/workbook as step 1, including any state
   override. A local WSL clear does not clear Windows metadata. Keep metadata
   and operations stopped if verification fails or the original context is
   unavailable. Use `recovery clear --force` only after manual Excel recovery is complete
   and the user explicitly accepts its effects: it does not stop VBA, close Excel, discard
   changes, prove safety or bypass common markers. From WSL, add `--wsl`.
6. Verify with `xlflow status --json` on Windows or `xlflow status --wsl --json`
   from WSL in that same Windows account and original project/configuration.
   Verify the reported workbook resolves to the actual failed target, not merely
   the configured default. Status does not enumerate all common markers. Recheck **every inventory key**,
   including source roots and ancestors retained by Excel pull. Resume only
   after Excel recovery is clear and the complete offline common-marker check
   is finished; otherwise keep stopped. A clear workbook status alone is not
   sufficient.

## Complete Common-Marker Inventory

Build an offline table from the failed operation's effective configuration and
overrides: every workbook path (input/base/output/save-as), every source root
(modules/classes/forms/workbook modules), and each canonical source-root ancestor
through its drive root. File pull can leave multiple roots/ancestors; Excel pull
can retain those markers alongside the workbook quarantine. Deduplicate within
each scope, allowing different volumes. Resolve from the original project,
including supported symlink/junction/SUBST aliases. If identity cannot be
reconstructed, retain markers and escalate.

For each canonical resource, record scope (`workbook` or `source_tree`), volume
namespace and common key. The key is lowercase hex SHA-256 of UTF-8
`xlflow/common/v1` + NUL + scope + NUL + volume-relative canonical path. Use `/`
separators, omit drive/leading slash, fold only ASCII A-Z to a-z; the drive root
has an empty relative path. This is not the host-local LockID. Only supported
shared mappings have common namespaces; maintain native safety checks elsewhere.

Inspect `<namespace>/<key>/writer.json` and every individual owner file inside
`<namespace>/<key>/readers` for **all table keys**. Save exact paths and contents.
Busy/cleanup output reports only some paths, possibly a readers directory.
Status can report a workbook `common_marker` only with an Excel recovery record,
contains no token, and omits source-root/ancestor markers. Do not rerun pull to
find the next conflict while cleanup is in progress.

Preserve each exact path and its contents. For complete JSON, compare `key` to
the independently computed directory key and compare `token` to an independent
operation record when available. Normal file push does not persist a separate
copy of its random token. Without that record, or for empty/partial JSON left
between create-new and publication, independently reconstruct resource/scope/key
from the preserved failed invocation/configuration, account for every possible
holder on both hosts, and confirm each has ended with retries/restarts disabled.
An isolated fixture with one known participant and confirmed exit is one example;
a stored host PID, age or key match alone is insufficient. Only if this offline
evidence establishes the exact file as an orphan within the affected recovery
scope may it be removed. Preserve/recheck the contents/token before removal
while maintaining the offline state; any change stops cleanup for reassessment.
Lack of a token copy alone proves neither ownership nor a live owner. Never
infer ownership from PID, age, filename alone or empty contents; never invent a
token. Preserve foreign and unconfirmed files and escalate. Keep affected
operations stopped if any relevant ownership or inventory remains uncertain.

Remove only individually confirmed orphan files. Never recursively delete or
replace namespace, key or readers directories, unrelated files or live owners.
Reinspect writer and reader locations for **every key**, accounting for remaining
files, before taking the file-only or Excel completion branch. Removing only the
first reported marker is insufficient.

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
