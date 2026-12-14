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
   and diagnostics. Determine whether Excel recovery applies. For Excel, inspect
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
   Status does not enumerate all common markers. Recheck **every inventory key**,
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

For complete JSON, compare `key` to the independently computed directory key and
check `token` against operation evidence; matching a resource key does not prove
owner identity. For empty/partial JSON left between create-new and publication,
preserve evidence and independently confirm resource/scope/key plus all possible
holders stopped on both hosts before confirming that exact file orphaned. Never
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
