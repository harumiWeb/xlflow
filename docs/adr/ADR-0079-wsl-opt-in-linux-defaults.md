# ADR-0079: Explicit WSL Windows Execution and Uniform Linux Defaults

## Status

Accepted (owner-approved breaking change, Issue [#1009](https://github.com/harumiWeb/xlflow/issues/1009)).
Amends execution selection and Linux defaults in ADR-0011, ADR-0060 and ADR-0061.

## Context

Automatic WSL delegation predates the saved-workbook file workflows. WSL detection
currently changes command execution, backend defaults and live-session probing.
Consequently a Linux environment with a WSL-derived kernel can require Windows
executables or Windows-visible paths for otherwise pure-Go work. Container-marker
exceptions in #937 cannot establish a reliable universal Linux execution default.

## Decision

All Linux environments use local file workflows by default, independently of WSL
identity and interop availability. Preserve native Windows defaults. Resolve the
execution target before backend selection: opt in with global `--wsl` or
`XLFLOW_WSL=1`, then let the existing Windows CLI resolve its backend defaults.
An explicit backend remains explicit, including Windows file execution. An Excel
backend request by itself never opts in to Windows execution.

CLI Boolean values override the environment, allowing `--wsl=false`. The public
environment accepts only `1`, `0`, or unset; invalid values fail unless overridden.
On unsupported hosts a true request fails with a remedy. Source-only commands and
help/completion stay local. A true request does not silently revert to local
execution after an interop, executable, translation or launch failure.

WSL detection describes identity, including WSL-derived containers. Probe interop
separately only for requested delegation, using filesystem metadata without a
Windows probe process. Local file execution does not search Windows binaries or
convert Windows paths. Consume only delegation flags, disable the public request
in the child, and retain the internal recursion marker and existing process/output
contracts. Add diagnostic execution fields; report unprobed availability as null.

Keep lock files and recorded session safety checks. Local Linux cannot prove the
liveness or identity of a foreign Windows session without violating the no-probe
contract, so recorded Windows session paths conservatively block file mutation.
Users must close/save the real session before resolving stale session metadata.
File operations continue to report that VBE validation was not performed.

No automatic migration warning is emitted: the local file default is intentional,
and warnings would add noise to ordinary Linux or cloud workflows. Help, structured
diagnostics, the changelog and migration instructions communicate the change.

## Consequences

- Linux projects under `/home` and WSL-derived kernels work without Windows setup.
- WSL users must explicitly opt in to their former Excel delegation workflow.
- Backend selection cannot accidentally cross the operating-system boundary.
- Shared file operations retain conservative safety without interop dependency;
  a foreign or stale Windows session record may require deliberate cleanup.
- `/mnt/<drive>` remains necessary only for delegated paths. Supported file
  formats and VBE/runtime validation limits remain unchanged.

## Alternatives Considered

- Keep automatic delegation with more environment exceptions: rejected because
  identity cannot establish execution intent or availability.
- Delegate whenever `--backend excel` is supplied: rejected because backend and
  execution target are independent choices.
- Probe Windows in local file safety gates: rejected because local operation must
  not depend on interop. Keep filesystem checks and conservative session records.
- Warn on every local WSL invocation: rejected because it produces recurring noise
  and can mislead ordinary Linux/container users.

## Evidence and Related Contracts

- `internal/cli/wsl_delegation.go`, `internal/cli/root.go`, `internal/wsl/wsl.go`
- `internal/cli/wsl_opt_in_test.go`, `internal/wsl/wsl_test.go`
- `docs/specs/cli-contract.md`, `docs/specs/file-push.md`, `docs/specs/file-pull.md`
- `vitepress/tutorials/wsl.md`, `README.md`, `README.ja.md`
