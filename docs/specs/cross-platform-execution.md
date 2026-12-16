# Cross-platform execution and native macOS

Issue: [#1011](https://github.com/harumiWeb/xlflow/issues/1011). Baseline:
`28d62ea4917bbe38ffe79ff9a2eac956e333a497` (WSL #1009 / merged #1010).

## Execution model

| Host                    | Default                           | Native Excel      | Windows delegation                                       |
| ----------------------- | --------------------------------- | ----------------- | -------------------------------------------------------- |
| Windows                 | Excel (file explicitly available) | COM / .NET bridge | Not applicable                                           |
| Linux                   | File                              | No                | No                                                       |
| WSL / WSL-derived Linux | File                              | No                | Explicit `--wsl` / `XLFLOW_WSL=1`, with verified interop |
| macOS 15+ arm64 / amd64 | File                              | No                | Unsupported                                              |

Backend selection and execution target are separate. macOS shares the Linux
new/init/pull/push, saved-workbook inspection, pack, UserForm compiler and
source analysis paths. It does not expand the Linux feature set. A file
operation never proves VBE compilation or macro execution. Mac Excel being
installed does not enable automation. No AppleScript/JXA or alternative VBA
runtime is used.

macOS rejects Excel-only commands in the root pre-run before command-wide
leases, project scaffolding, source publication or bridge discovery. Explicit
Excel requests use the established `environment` error and exit 3. WSL opt-in
uses `wsl_environment_unsupported` with existing structured output. Invalid
arguments retain Cobra/config error contracts. Explicit false overrides the
environment. Missing COM is normal for file doctor; its absence does not make
doctor fail. Capability/doctor execution diagnostics add host architecture,
default/available backends, native Excel and Windows delegation support.

## Filesystem and coordination boundaries

Darwin uses existing Unix flock leases, source ancestor intents, same-directory
staging, rename replacement and no-clobber hard-link publication. Unsupported
hard links fail before destination replacement. Permissions and cleanup errors
are propagated; no permissive fallback is introduced. System temporary and
cache/config paths use Go OS facilities; no `/proc` or Windows process probe
is required on macOS. Source encodings remain UTF-8 with existing 1252/932
OVBA conversions.

Source edits retain their strict rejection of user-controlled symlinks. On
Darwin only, the exact OS aliases `/var`, `/tmp` and `/etc` are rewritten to
`/private/...` after verifying their expected link target, before capture.
The user-controlled remainder is never passed through `EvalSymlinks`.
Capture, stale checks and publication then retain the physical path. This
supports macOS's standard temporary directories without permitting arbitrary
source symlink traversal.

APFS can be case-sensitive or case-insensitive and supports canonically
equivalent Unicode names. Darwin coordination keys use Unicode NFD and case
folding without rewriting IO filenames. This intentionally serializes some
distinct names on case-sensitive volumes rather than admitting alias writers.
Symlinks resolve through the existing nearest-ancestor identity routine.
Hard-link aliases, alternative mount paths and concurrent filesystem namespace
changes are not guaranteed equivalent. Keep one canonical project path.

The Windows/WSL volume-root `.xlflow-coordination-v1` protocol is unchanged.
Darwin does **not** invent a mapping to that namespace, require a writable `/`
or reject normal `/Volumes/...` file operations. Its native leases coordinate
participating processes using the same user's cache namespace on one host.
No cross-host, cross-user, SMB/NFS, cloud synchronization or Mac/Windows
shared-volume exclusion guarantee is made. Stop all other writers before
working on transferred or shared files; never rely on local Mac leases to
exclude remote Excel.

Office `~$` owner files and saved xlflow session metadata remain safety gates.
There is no Mac Excel-open detector: absence of an owner file does not prove
the workbook is closed. Close Excel and any other workbook writers before
file push/pack/rollback. Windows open-state probing and WSL shared admission
remain platform-specific and retain their existing fail-closed behavior.

## Editor boundary

The VS Code extension executes an installed CLI via configured `xlflow.path`
or PATH; it has no bundled CLI downloader or platform asset resolver. Update
checks open release/install guidance and do not replace executables. LSP,
source editing and the UserForm Designer remain portable. Excel execution
comes from CLI capability diagnostics; legacy CLIs use one conservative
Windows-only fallback. Palette/context commands and managed/terminal command
runners gate live operations; UserForm builds gate before saving drafts.
Capabilities are advisory UI metadata; the CLI remains the enforcement point.
Automatic session refreshes on unsupported execution targets remain inactive
in local file mode, without a live session query or warning. Configuration
changes re-evaluate the CLI capability; explicit session/live actions retain
the normal rejection guard. Backend descriptors must include their default in
the backend map, including portable doctor, so the editor retains them.

## Native builds and distribution

CGO is required by tree-sitter. Release candidates for each Darwin architecture
build and execute natively with the runner's clang and Apple SDK; no third-party
runtime is introduced. PRs execute the Intel suite and cross-build arm64 on
Intel without claiming arm64 runtime acceptance. Main, daily and manual checks
execute both architectures. Deployment target is macOS 15.0, matching the oldest tested native
runner. `otool -L` rejects non-system dynamic dependencies. Candidate archives
use `xlflow_darwin_arm64.tar.gz` and `xlflow_darwin_x86_64.tar.gz`; combined
release hashes are `checksums-darwin.txt`. Native runner evidence and binary
hashes are retained alongside candidates. Cross-building alone is insufficient.

An ad-hoc codesign integrity signature is applied before hashing. There is no
Developer ID certificate or Apple notarization credential configured. Artifacts
must not be described as Developer ID signed or notarized. GitHub provenance
attestation and SHA-256 verification do not substitute for Apple notarization.
No membership or paid signing service is required by this implementation.

Official references, checked during implementation:

- [GitHub-hosted runners](https://docs.github.com/en/actions/reference/runners/github-hosted-runners):
  `macos-15` arm64 and `macos-15-intel` x86_64 are standard hosted choices.
- [Apple notarization](https://developer.apple.com/documentation/security/notarizing-macos-software-before-distribution/)
  and [Developer ID](https://developer.apple.com/help/account/certificates/create-developer-id-certificates/).

## Verification contract

Main/daily/manual and release native acceptance execute both architectures,
portable Go tests and vet, native
archive extraction, 1252/932 new/init/pull/push/pack source-preservation checks,
UserForm round trips, saved-file inspection, lint/fmt/analyze, LSP initialize
and shutdown, doctor/capabilities, unsupported requests and no Windows probes.
Existing Unix and Darwin alias tests cover lease and publication contracts.
Windows/Linux/WSL evidence must be reported separately. Actual Mac Excel open
detection, cross-host locks and Developer ID/Gatekeeper approval are unverified.

The always-emitted `macOS PR gate` requires native Intel acceptance and Apple
SDK arm64 compile/link/inspection. It does not claim native arm64 execution.
Native candidates must match the exact source, architecture and tested binary
hash before release; all-platform candidates precede formal publication. See
[macOS CI and release acceptance](macos-ci-acceptance.md) for gates, evidence,
failure classification and recovery boundaries.
