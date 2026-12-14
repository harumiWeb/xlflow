# ADR-0080: Common Windows and WSL File Leases

## Status

Accepted for implementation under the owner's expanded Issue #1009 scope.
Merge remains subject to the owner's review of implementation and evidence.
Extends ADR-0079 and the host-local coordination contracts in ADR-0018.

## Context

Local WSL file writes and Windows Go/.NET writes can reach the same saved workbook
and source tree. Their per-user cache directories and native lock primitives do
not provide one exclusion boundary. A local DrvFS probe confirmed that holding a
Windows byte-range lock did not block either Linux lockf or flock. Simply changing
the lock filename or mapping path identities would therefore be insufficient.

## Decision

Retain host-local OS leases and add a common filesystem admission protocol on
Windows drive volumes and their verified WSL DrvFS mounts. Its stable namespace
is `.xlflow-coordination-v1` at the volume root. The same volume-relative,
case-folded canonical path and resource scope produce the same SHA-256 key on
Windows and WSL. Resolve existing links before deriving the volume-relative key.
Ancestor source intents stop at the common volume root, matching Windows.

The common protocol uses atomic create-new owner files, independently of OS byte
locks. An exclusive caller first creates a fixed writer marker and then rejects
any existing reader marker. A shared caller creates its unique reader marker and
then rejects an existing writer. This ordering cannot admit a writer and reader
simultaneously: either the writer observes the reader, or the reader observes the
writer. Races can reject both, which is safe. Readers and independent resources
remain concurrent. Every unsuccessful acquisition cleans only its own marker.

Go file workflows and the Windows bridge participate. The Go parent can lend its
workbook token to its bridge child; the child validates the grant against the
expected resource and existing marker, and never releases a borrowed token.
Bridge source publication holds exclusive source roots and shared ancestors;
source reads hold shared intents. A failed partial acquisition releases the
already-acquired tokens in reverse order. Cancel never reclaims another token.

Markers persist across crashes. No TTL, host PID lookup, foreign process kill or
automatic stale-owner deletion is permitted. Offline recovery requires stopping
all xlflow/bridge writers on both hosts, inspecting the exact resource markers,
and removing only the confirmed orphan markers before restarting. An uncertain
Excel result retains a common quarantine rather than allowing local file writes.

Creating the common namespace can require filesystem permission setup. Refuse
unsupported or unverified shared mappings and namespace I/O failures before
mutation; do not fall back to host-only locking. Pure local Linux filesystems
retain their host-local locks and require no Windows process or binary probe.
Windows junction/WSL symlink aliases must converge or fail before admission.

## Consequences

- Windows and WSL writers use one admission boundary without interop processes.
- Crash recovery requires deliberate offline action; availability is traded for
  avoiding unsafe cross-host liveness assumptions or deletion of a live lease.
- Stable namespace directories remain after release; owner markers are transient
  except after a crash or uncertain result. Do not delete or replace the namespace
  while any writer is active.
- All participating Go CLI and .NET bridge binaries must be upgraded together.
  Older binaries do not honor the protocol; mixed-version concurrent writes are
  unsupported and cannot be made safe by a new binary alone.
- Unsupported network/alias mappings must fail safely; this does not claim
  universal distributed locking or protection from arbitrary external editors.

## Alternatives Considered

- Shared native lock files: rejected by real DrvFS lock-interoperability evidence.
- Implicit delegation or banning mounted file workflows: conflicts with explicit
  execution selection and the Linux local-file contract.
- PID or timeout based stale-token reclamation: rejected because host PID spaces
  differ and a paused live owner must never lose its lease.
- Document concurrent-host writes as unsupported without implementing exclusion:
  the owner explicitly requested implementation before merge judgment.

## Evidence and Related Contracts

- `internal/coordination/lock.go`, `internal/coordination/lock_unix.go`
- `internal/filepush/filepush.go`, `internal/excel/coordination.go`
- `bridge/dotnet/src/Xlflow.ExcelBridge/BridgeHost.cs`
- `docs/specs/workbook-coordination.md`
- Issue [#1009](https://github.com/harumiWeb/xlflow/issues/1009), PR [#1010](https://github.com/harumiWeb/xlflow/pull/1010)
