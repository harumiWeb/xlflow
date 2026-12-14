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

For offline recovery:

1. Stop all CLI/bridge/Excel writers for the affected resource on both hosts,
   including automatic retries and commands holding shared reader leases, and
   keep them stopped through the final
   verification below. A source-tree lease can also cover ancestors: stop all
   writers sharing the affected lease key, not just one workbook command.
2. Locate the exact marker using the busy error or cleanup warning. Status can
   report `common_marker` only when an Excel recovery record exists; its absence
   does not prove common markers are absent. A busy path can name a `readers`
   directory: inspect its individual owner files without deleting the directory.
   Status contains a path, not an owner token. For complete JSON, inspect `key`
   and `token` and confirm the canonical resource and owner before removal.
3. A crash after create-new but before JSON publication can leave an empty or
   incomplete owner file with no usable `key` or `token`. Preserve its exact path,
   contents and failure output as evidence. Independently verify the canonical
   resource, scope and matching key directory using the supported drive mapping
   and the failed operation's diagnostics; do not guess from a filename alone.
   Only with every writer sharing that key confirmed stopped on both hosts can
   that exact incomplete file be confirmed orphaned and removed offline. If the
   resource or stopped ownership cannot be established, retain it and escalate.
   Do not invent a token or infer ownership from PID, age or an empty file.
4. Remove only individually confirmed orphan owner files. Keep the namespace,
   resource-key and reader directories, unrelated files and live owners intact;
   never recursively delete or replace them.
5. While writers remain stopped, finish Excel recovery separately. After the
   affected Excel process has ended, use verified `xlflow recovery clear` on
   Windows or `xlflow recovery clear --wsl` from WSL. Verify recovery is clear
   with `xlflow status --json` on Windows or `xlflow status --wsl --json` from
   WSL; this status check does not enumerate common markers. Re-inspect the exact
   affected marker locations offline. Restart writers only after both common
   orphan cleanup and Excel recovery verification complete. If verification
   fails, keep writers stopped. `--force` does not prove common ownership or
   replace offline recovery.

This coordinates upgraded xlflow writers on supported shared paths. It does not
provide arbitrary network distributed locking or stop external editors.

`process cleanup <pid>` acquires workbook/common admission only when a recovery
record matches that PID. Without a matching record, a common owner marker does
not block the process action; do not rely on it to protect unsaved work.
Manually stop the recorded affected Excel process first, without removing the
common quarantine. Only after all affected writers stop may confirmed orphan
tokens be removed offline. Do not use another host's PID to infer token ownership.
