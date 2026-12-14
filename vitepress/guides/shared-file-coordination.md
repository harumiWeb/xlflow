# Shared Windows and WSL files

Upgraded CLIs and the .NET bridge add common leases to host-local OS leases,
Office lock files, session checks and atomic publication.

## Setup

Upgrade both CLIs and the bridge together. Old binaries ignore common markers;
mixed-version concurrent writers cannot be made safe by a new binary alone.
Markers live at `<drive>:\.xlflow-coordination-v1` on Windows and
`/mnt/<drive>/.xlflow-coordination-v1` on WSL. The namespace is created on first
use; participating accounts need permission to create/read/delete their markers.
Permission and I/O failures stop operations without host-only fallback.

Windows requires fixed local drive paths. WSL verifies standard DrvFS drive-root
mounts using Linux mount metadata, without Windows processes. UNC, `\\wsl$`,
network/mapped drives, custom DrvFS aliases and unverified shared mappings fail
safely. Pure local Linux filesystems retain host-local coordination. Existing
symlink/junction ancestors are resolved before key generation; hard-link and
volume-mount aliases are not claimed equivalent. Non-ASCII characters with case
variants fail safely to avoid Go/.NET Unicode-table disagreement; uncased names
such as Japanese text remain supported.

Windows SUBST and junction paths resolve through the final DOS volume before
selecting the namespace, including missing output paths through their existing
ancestors. A DrvFS subtree bind is not a drive-root mapping and is rejected.

## Concurrency and recovery

Atomic create-new reader/writer markers coordinate shared/exclusive admission.
Source roots retain shared ancestor intents. Independent resources and compatible
readers remain concurrent. Busy failures identify the marker or reader directory.

`session status` remains a parallel observer. Local Linux/WSL `status` leaves
unprobed Windows session and saved-state values unknown. Use
`doctor --wsl=false` for local checks even when `XLFLOW_WSL=1` is set.
If owner-token release fails, `coordination_cleanup_failed` identifies the
remaining marker; a completed publication stays successful. Inspect the warning
before retrying, because the retained marker can block later writers.

Completion and cancellation release only the owner's tokens. A crash or uncertain
Excel result leaves markers that block new writes. Tokens never expire and are
never reclaimed using host PIDs; Windows and WSL have different PID spaces.

For offline recovery, complete the following procedure before resuming any
affected work. A successful workbook status check alone is insufficient.

1. Preserve the failed invocation, its project/configuration and path overrides,
   diagnostics and cleanup warnings. Record which host and Windows account ran
   any Excel operation. Establish whether an Excel recovery record applies;
   local Linux status leaves Windows recovery unprobed and cannot prove its
   absence. For Excel recovery, first compare the failed invocation's actual
   workbook identities, including `--input` and output/save-as overrides, with
   the original project's configured `excel.path`. Current `status` and
   `recovery clear` target only `excel.path`: neither accepts `--input` or a
   workbook argument, and `--wsl` changes the execution host, not the target.
   For example, after `run --input Other.xlsm` fails with `Book.xlsm` configured,
   a clear status for Book does not verify Other. If any affected Excel recovery
   target is not the configured canonical workbook, stop affected operations,
   retain the markers and escalate **before cleanup or clear**. Do not silently
   edit configuration, switch projects/accounts, or force-clear another target.
   This CLI provides no direct recovery-target override. If the operation's
   history or recovery state is uncertain, keep quarantine and escalate rather
   than assuming file-only recovery.
2. Stop all participating CLI/bridge/Excel operations on both hosts, including
   automatic retries and shared readers, for every affected workbook/source
   resource. Include operations sharing any affected ancestor lease key. Keep
   them stopped throughout inventory, cleanup and the applicable final checks.
   Ask the owner to close external Excel sessions without saving uncertain state.
3. Build a complete offline inventory from the failed operation's effective
   configuration, not just its first busy path. Include every workbook path
   (input/base/output/save-as), all source roots (modules, classes, forms and
   workbook modules), and each canonical source-root ancestor through its drive
   root. Excel pull can retain these source markers as well as workbook markers;
   file pull can leave multiple roots and ancestors after a crash. Deduplicate
   canonical paths within each scope; roots may use different volumes.

   Resolve paths from the original project, including existing symlink/junction
   and SUBST aliases, using the supported mapping described above. For each
   resource, record its scope (`workbook` or `source_tree`), canonical path,
   volume namespace and coordination key. The key is lowercase hexadecimal
   SHA-256 of UTF-8 `xlflow/common/v1` + NUL + scope + NUL + the volume-relative
   canonical path, with `/` separators and only ASCII A-Z folded to a-z. Omit
   the drive and leading slash; the drive root has an empty relative path. This
   is the common key, not the host-local LockID. Paths outside a supported
   shared mapping have no common namespace; keep their native safety checks.

   Inspect `<namespace>/<key>/writer.json` and **every owner file** in
   `<namespace>/<key>/readers` for **every inventoried key**. Save exact paths and
   contents, including empty/partial files. Busy/cleanup output helps correlate
   files but reports neither the complete key set nor all owners. A busy path
   may name a readers directory; do not delete that directory. Status can show
   `common_marker` only with an Excel recovery record, contains no owner token,
   and does not enumerate source-tree/ancestor markers. Never retry a pull to
   discover the next key while cleanup is in progress.

4. Confirm each file individually. Preserve its exact path and contents. For
   complete JSON, compare `key` with the independently computed directory key
   and compare `token` with an independent operation record **when one exists**.
   Normal file push does not persist a separate copy of its random marker token;
   lack of that copy is not by itself proof of either ownership or a live owner.
   Without an independent token record, or with empty/partial JSON from a crash
   before publication, use independent offline evidence: reconstruct the failed
   operation's resource/scope/key from its preserved invocation/configuration,
   account for every possible holder of that key on both hosts, and confirm
   those operations have ended with retries/restarts disabled. A controlled
   fixture with only one known participant and a confirmed exit is one example;
   a stored host PID, age or key match alone is insufficient. Only if that
   evidence establishes the exact file as an orphan within the affected recovery
   scope may it be removed. Snapshot the file and recheck its contents/token
   before removal while the offline state is maintained; any change requires
   stopping cleanup and reassessing. Do not infer ownership from
   PID, age, filename alone or empty contents; do not invent a token. Retain
   foreign or unconfirmed files and escalate. If the full affected inventory or
   orphan status cannot be established, keep affected operations stopped.
5. Remove only individually confirmed orphan owner files. Preserve namespace,
   resource-key and readers directories, unrelated files and live owners; never
   recursively delete or replace them. Re-inspect writer and reader locations
   for **all inventory keys**, including every source root and ancestor, and
   account for any remaining files before proceeding. Removing only the first
   reported workbook marker is not completion.
6. Complete the applicable recovery branch while affected operations stay stopped:
   - **Known file-only operation, with no applicable Excel recovery record:**
     Excel recovery is not applicable. Once the complete common-orphan cleanup
     and inventory recheck are finished, affected file workflows may resume.
     Windows interop, `recovery clear --wsl` and `status --wsl` are not required;
     local Linux/container workflows remain local. This branch must not be
     inferred merely from missing `common_marker` or unprobed Windows status.
   - **Excel recovery record exists and every affected target passed step 1's
     configured-workbook identity check:** after the affected Excel process ends,
     run `xlflow recovery clear --json` and `xlflow status --json` on Windows,
     or `xlflow recovery clear --wsl --json` and `xlflow status --wsl --json`
     from WSL. Both commands must use the **same Windows account and original
     project/configuration/workbook** as the affected operation, including any
     state-directory override. Another account/project can report no recovery
     while leaving the actual record intact. Keep operations stopped until
     Excel recovery is verified clear **and** all inventoried common markers,
     including retained source-tree/ancestor markers, have been checked offline.
     If verification fails or that Windows context is unavailable, retain the
     quarantine and escalate. `--force` proves neither common ownership nor
     Excel safety and does not replace offline recovery.

Examples of applying the complete procedure:

| Failure and evidence                                                                | Safe completion                                                                                                                                                                                                                                                      |
| :---------------------------------------------------------------------------------- | :------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| File-only push leaves complete `writer.json`, with no separate token record         | Independently establish the affected canonical resource and every possible holder stopped; preserve/recheck the exact file, clean confirmed orphans across the inventory, then resume locally without Windows interop. Uncertain evidence means retain and escalate. |
| A token was independently recorded before the crash                                 | Compare it, but still verify resource identity, all holders stopped and every inventory key; a token match alone is insufficient.                                                                                                                                    |
| Pull has modules/classes roots and shared ancestors; one marker has incomplete JSON | Inspect every root/ancestor key and individual reader owner, not just the first busy path. Apply the same independent offline evidence to the incomplete file; retain foreign/unconfirmed files.                                                                     |
| Excel failed on configured `Book.xlsm`                                              | After complete inventory cleanup and process shutdown, verify clear/status for Book under the original Windows account/project, then recheck all source/ancestor keys before resuming.                                                                               |
| `run --input Other.xlsm` failed while `Book.xlsm` is configured                     | Stop and escalate at step 1. Neither plain nor delegated clear/status can select Other with this CLI. Preserve the quarantine; do not change configuration or use Book's clear result as proof for Other.                                                            |

This coordinates upgraded xlflow writers on supported shared paths. It does not
provide arbitrary network distributed locking or stop external editors.

`process cleanup <pid>` acquires workbook/common admission only when a recovery
record matches that PID. Without a matching record, a common owner marker does
not block the process action; do not rely on it to protect unsaved work.
Manually stop the recorded affected Excel process first, without removing the
common quarantine. Only after all affected writers stop may confirmed orphan
tokens be removed offline. Do not use another host's PID to infer token ownership.
