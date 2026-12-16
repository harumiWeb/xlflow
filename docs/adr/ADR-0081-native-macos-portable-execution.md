# ADR-0081: Native macOS through the Portable File Execution Model

## Status

Accepted for the portable execution model implemented in merged PR #1013.
The owner subsequently approved separating PR validation from native release
acceptance after repeated hosted arm64 acquisition cancellations. This changes
when arm64 runtime regressions are detected, not the release support boundary.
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

For every PR, execute the full native Intel suite and cross-build/link arm64
with CGO, clang and the Apple SDK on Intel. Mark cross-build evidence as not
executed; it cannot satisfy native acceptance. Run both architectures natively
on main pushes, daily and on manual invocation. Before publication, build each
Darwin architecture natively, execute its extracted archive, and verify both
architectures' source, host, run and hash evidence. Cross-compilation alone is
insufficient for release. Target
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
- PRs no longer wait for standard hosted Apple Silicon capacity. An arm64-only
  runtime regression can therefore reach main before native acceptance detects
  it; it must block release until fixed. Intel capacity is also not guaranteed.
- Required PR results are evaluated by one always-emitted aggregate job. A
  failed, cancelled, skipped, absent or unknown required result never becomes
  a successful acceptance. No path selection or automatic rerun is introduced.
- Windows, Linux and Darwin candidates are staged before formal release or
  package publication. Native acceptance validates the exact archives later
  published; publication cannot rebuild them. Incomplete publication remains
  a draft and requires deliberate recovery.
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
- Require native arm64 on every PR: strongest pre-merge runtime coverage, but
  repeated runner acquisition failures block unrelated changes before tests
  start. The owner accepted delayed arm64 runtime detection in exchange for a
  PR gate independent of that pool.
- Select native jobs by paths: shared Go dependencies and toolchains can affect
  arm64 too; classification would add a fragile second coverage policy.
- Larger hosted or self-hosted Macs: require separate financial, ownership and
  security decisions. Runner group routing does not reserve provider capacity.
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
- [CI and release acceptance](../specs/macos-ci-acceptance.md),
  `scripts/release/crossbuild-darwin.sh`, `scripts/release/darwin-evidence.py`,
  `scripts/release/test_acceptance.py`, `scripts/cicontract/workflow_test.go`.
- Hosted acquisition failures with runner_id=0 and no executed steps:
  [PR #1016 attempt 1](https://github.com/harumiWeb/xlflow/actions/runs/49556521448/attempts/1)
  and [PR #1019 attempt 1](https://github.com/harumiWeb/xlflow/actions/runs/49674407457/attempts/1).
  Their explicit capacity annotations are infrastructure evidence, not test
  regressions or passing runtime evidence. Existing PR #1019 acceptance is not
  retroactively relaxed by this decision.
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
