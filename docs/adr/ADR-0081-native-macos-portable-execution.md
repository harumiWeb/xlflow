# ADR-0081: Native macOS through the Portable File Execution Model

## Status

Proposed; implemented under the owner's Issue #1011 scope. Both native
architectures passed acceptance at `448a1929`; merge remains subject to
independent review and validation of subsequent corrections.
Extends the execution selection in ADR-0079 without changing the verified
Windows/WSL admission boundary in ADR-0080.

## Context

The WSL opt-in baseline (`28d62ea4917bbe38ffe79ff9a2eac956e333a497`) already
separates local file work from Windows execution. Most file, source-analysis,
UserForm compiler and editor paths are portable, but Linux-only defaults send
native macOS toward unsupported Excel automation. Duplicating the Linux
backend would create divergent format, safety and diagnostic contracts.

Darwin also exposes real filesystem differences: standard root aliases such
as `/var` point into `/private`, while APFS volumes can differ in case
sensitivity and treat canonically equivalent Unicode names as aliases.
Neither those aliases nor a mounted shared volume establish a verified mapping
to the Windows/WSL common lease namespace.

## Decision

Share the Linux file-backend defaults and implementation with macOS. Keep
native Windows Excel defaults and explicit WSL delegation unchanged. Native
macOS never delegates to Windows and does not automate Mac Excel. Reject
unsupported requests before command side effects using existing structured
error/exit families. Doctor and capabilities describe the host architecture,
local defaults, available backends and execution support independently.

Retain Unix leases, source ancestor intents and atomic publication. Fold case
and canonical Unicode in Darwin coordination keys only, preserving IO names.
This deliberately accepts conservative contention on case-sensitive volumes.
Source capture rewrites only verified OS root aliases to their physical
`/private/...` path and continues rejecting user-controlled symlinks. Error
projections resolve the display root so physical capture paths retain the
project-relative JSON contract.

Do not invent a Mac-to-Windows common namespace, require writable volume roots
for ordinary Mac files, or claim cross-host exclusion. Document one-host,
one-user coordination, external-writer closure requirements and the absence of
a Mac Excel-open detector. ADR-0080's Windows/DrvFS guarantees and fail-closed
rules remain unchanged.

Use CLI execution capabilities for VS Code live actions, backed by CLI
enforcement. Keep one conservative legacy fallback rather than OS checks at
each action. Source/LSP/Designer editing remains available locally. Legacy
default workbook execution is restricted until metadata or explicit file mode
can establish the intended path.

Build each Darwin architecture natively with CGO, clang and the Apple SDK on
GitHub-hosted runners. Execute extracted archives and preserve architecture,
source SHA and hash evidence; cross-compilation alone is insufficient. Target
macOS 15, matching the native runner baseline, and reject non-system dynamic
dependencies. Supply separate arm64/x86_64 archives and one combined release
checksum manifest. Apply an ad-hoc integrity signature, without claiming
Developer ID signing or notarization when credentials are unavailable.

## Consequences

- Linux/macOS share format limits, source preservation and unsupported-feature
  boundaries; changes to those paths require portable regression coverage.
- Mac users can use file/source tools without Excel, .NET or an alternative
  VBA runtime, but must transfer compile/run acceptance to Windows Excel.
- Local case/Unicode aliases converge conservatively; distinct case-sensitive
  names can contend. Hard-link/mount aliases and remote writers remain outside
  the claimed identity and exclusion boundary.
- Source symlink protection remains strict while normal macOS temp paths work.
- Older Mac versions are not implied supported by successful cross-builds.
- Ad-hoc signatures and GitHub provenance do not satisfy Apple notarization.
  Installation guidance must respect Gatekeeper and managed-device policies.
- Native CI and public release infrastructure are added without publishing a
  release, purchasing services or changing version numbers in this task.

## Alternatives Considered

- A second Darwin backend: unnecessary duplication of Linux's existing paths.
- Treat every non-Windows OS as newly supported: exceeds the requested scope
  and would advertise untested platforms and native dependency behavior.
- AppleScript/JXA or a Mac Excel bridge: explicitly outside the owner scope.
- Reuse a volume-root namespace on arbitrary Mac mounts: lacks verified
  cross-host identities/atomic admission evidence and can break normal writes.
- Resolve all source symlinks before editing: weakens the existing stale-write
  and user-controlled-link boundary; only verified OS aliases are accepted.
- Release cross-built binaries without native execution: insufficient for CGO,
  filesystem and editor execution acceptance.
- Claim notarized distribution or buy signing services: no credentials or
  purchase authorization; document the actual ad-hoc signing boundary.

## Evidence and Related Contracts

- Issue [#1011](https://github.com/harumiWeb/xlflow/issues/1011), review-ready PR
  [#1013](https://github.com/harumiWeb/xlflow/pull/1013).
- [Cross-platform contract](../specs/cross-platform-execution.md),
  [CLI contract](../specs/cli-contract.md),
  [Mac setup](../../vitepress/guides/macos.md).
- `internal/cli/execution.go`, `internal/cli/wsl_delegation.go`,
  `internal/coordination/identity_darwin.go`, `internal/sourceedit/path_darwin.go`.
- `internal/cli/execution_test.go`, `internal/cli/fix_path_test.go`,
  `internal/sourceedit/path_darwin_test.go`, `scripts/test-portable-workflows.py`.
- `.github/workflows/macos.yml`, `scripts/release/build-darwin.sh`,
  `editors/vscode/src/nativeExecution.ts` and its focused tests.
- [Both native jobs](https://github.com/harumiWeb/xlflow/actions/runs/49317916175)
  passed full portable tests, vet, archive execution and installer checks at
  `448a1929`. Both archive hashes, native uname, Mach-O and source merge parents
  were independently verified. [Foreground comparisons](https://github.com/harumiWeb/xlflow/actions/runs/49317916182)
  also passed on both architectures, including expected negative-control failures.
- Independent review identified automatic editor session refresh and doctor
  descriptor consistency corrections. Automatic unsupported refreshes use local
  inactive state without invoking a live command; explicit actions retain the
  live guard. Real CLI JSON must preserve every descriptor through the editor
  parser. Subsequent revisions require their own CI and artifact evidence.
