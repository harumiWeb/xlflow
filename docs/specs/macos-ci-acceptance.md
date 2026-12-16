# macOS CI and release acceptance

This is the owner-approved CI policy extending ADR-0081. The support baseline
remains macOS 15+ on arm64 and x86_64. No paid runner, self-hosted Mac, path
selection, automatic retry or required-check settings change is included.

## Execution and check names

| Event                                      | Execution                                                                                                                                                                                                                                                                         | Aggregate result                                             |
| ------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------ |
| Every PR, including documentation changes  | `Darwin native (amd64)` on `macos-15-intel`: native archive, full portable Go tests, vet, installer and extracted CLI E2E. `Darwin cross-build (arm64, not executed)` on Intel: Apple SDK CGO compile/link, ad-hoc signature, Mach-O/minOS/dylib inspection; no target execution. | `macOS PR gate`                                              |
| main push, daily schedule, manual workflow | `Native Darwin (arm64)` on `macos-15`; `Native Darwin (x86_64)` on Intel. Both run the complete native suite.                                                                                                                                                                     | `macOS native acceptance`                                    |
| `v*` tag push                              | Stage Windows and Linux with their existing tests, bridge/build/smoke/SBOM checks and GoReleaser `--skip=publish`. Stage both Darwin architectures with the complete native suite.                                                                                                | `Release acceptance`, followed by `Publish accepted release` |

PR and main/manual modes share `.github/workflows/macos.yml`. Schedule runs on
the default branch. No workflow-level PR path filter is used. The Ubuntu PR
aggregate uses `always()` and requires the exact named job set with every
result equal to `success`. Failure, cancellation, skipped, absent and unknown
are unsuccessful. A green PR gate proves Intel runtime and arm64 build
acceptance only; an arm64-specific runtime regression can reach main. Native
main failures require correction or revert and prevent release acceptance;
they are not converted into successful checks to keep merges moving.

No existing PR's already authorized merge criteria are changed retroactively.
The owner controls any future GitHub required-check migration. First observe
the exact new check name and source, then change required settings explicitly.
If a merge queue is later introduced, add its event before requiring these
checks for that queue. The path-filtered foreground investigation is a separate
specialized check and is not represented as a permanent all-PR gate.

## Build and evidence boundary

`build-darwin.sh` admits the native host architecture. `crossbuild-darwin.sh`
admits only an Intel Mac targeting arm64 and never executes that target.
They share Apple SDK compile/package mechanics in `archive-darwin.sh`, which
keeps CGO enabled and sets the explicit clang architecture, SDK and macOS15
deployment target. `go build ./...` and the candidate CLI build must succeed.
Cross-built archives are retained in a distinctly named cross-build artifact
and their evidence mode is `cross-build`; native acceptance rejects them.

`darwin-evidence.py record` validates thin Mach-O executable architecture,
macOS15.0.0 minimum, system-only load dependencies and a strict ad-hoc signature.
It binds the archive to its binary bytes, source commit/tree/parents, version,
host uname/architecture, Apple SDK/clang/Go, image, run ID and attempt. Source
commit identity distinguishes PR head, synthetic merge, squash commit and tag
commit; these are not interchangeable even when their trees match.

Read tree and ordered parent headers from the exact raw commit object with
replacement refs disabled, and verify that object's Git hash against the full
expected commit ID. Revision traversal such as `git show --format=%P` can erase
parents at a shallow boundary and must not supply provenance. Native verification
resolves this expected object independently of the candidates and compares each
architecture's commit/tree/ordered parents to it. Agreement between candidate
files alone is insufficient. The exact commit object must exist locally;
missing or invalid objects fail closed. Parent history need not be fetched, and
empty parents are valid only for a root commit whose raw header has none.

The native test command creates an incomplete acceptance record before running
Go JSON tests, vet, the installer suite and `test-portable-workflows.py` against
the binary extracted from that archive. Commands must exit successfully; a
failed command cannot produce a passed acceptance record. E2E checks preserve
the existing 1252/932, UserForm, source-preservation, unsupported request,
no-Windows-probe, doctor/capabilities and LSP contracts. Nonzero expected CLI
outcomes inside that harness retain their explicitly asserted semantics.

Evidence filenames include the archive architecture (`arm64` or `x86_64`),
including `tests-darwin-*.jsonl`, `vet-darwin-*.log`,
`installer-darwin-*.log`, `workflows-darwin-*.json` and its log. Acceptance hashes
all evidence files. Verification requires both native architectures, matching
source/version/tree/parents/run/attempt, complete passed package results,
passed E2E and its actual binary hash/host, archive/binary hashes, exact checksum
entries and inspected Mach-O metadata. Missing or changed evidence blocks
publication. Retain ordinary conditional Go test skips as skips; never report
them as executed tests.

## Publication and recovery

Homebrew candidate CI follows the same pre-merge/post-merge native boundary:
PRs install/test Intel macOS and Linux candidates, while main pushes require
native arm64 macOS, Intel macOS and Linux. The separate macOS PR Intel/cross-build
and main/release both-native contracts above remain unchanged. PR cross-builds
do not prove arm64 installation. The exact recovery signer merge commit must
pass both native macOS and all three Homebrew hosts on main before recovery;
`recovery.validate` checks those official run identities and executed results
through the Actions API. Main capacity failure continues to stop publication.
Homebrew runs on every main push to provide this exact-SHA prerequisite. The
checker rereads main and current gate attempts; staging, signing and publication
each recheck at their effect boundary. GitHub supplies no atomic transaction
between those API reads and the effect, so a residual race remains explicitly
outside the guarantee.
See [Homebrew routing and trust boundary](./homebrew-release.md#candidate-ci-routing).

Candidate build jobs have read-only repository permissions. `Release
acceptance` always evaluates all three platform job results, resolves the tag
to the expected checkout commit and verifies both Darwin candidate manifests
plus Windows/Linux archive checksums and SBOM presence. It uploads verified
candidate bytes as one run/attempt-specific artifact. The publisher downloads
that exact artifact, rechecks it, and does no build. Generated Windows release
notes and package manifests are retained; package publication waits until the
accepted release is public.

Publication creates a draft for the existing tag (`--verify-tag`), uploads all
accepted archives/checksums/SBOMs and Darwin JSON/log evidence, and attests only
the accepted archives, checksum manifests and SBOMs selected by the release
workflow. Darwin JSON/log evidence is uploaded but is not an attestation subject.
Only then does it make the release public. A partial upload or attestation failure
leaves a draft. Existing releases are not overwritten by an automatic rerun;
inspect and recover the original verified bytes deliberately. Never rebuild
after acceptance to replace a public archive. Windows real Excel/VBIDE/pack
release preflight remains a separate local requirement; hosted smoke tests do
not establish it. File E2E never establishes VBE compilation or macro behavior.

GitHub release upload rejected a zero-byte `vet-darwin-arm64.log` for v0.40.0
with HTTP 400 `Bad Content-Length`. Empty successful vet output remains valid
evidence: do not insert text, change acceptance hashes or omit it silently.
The publisher now includes deterministic `darwin-evidence.tar.gz` containing
every original Darwin evidence file, including empty logs. Nonempty evidence
files also remain individually available; zero-byte logs are transported only
in the archive. The archive is a transport wrapper, not a rebuilt candidate or
an added attestation subject. Archive/checksum/SBOM attestation scope is unchanged.

The explicit `recover-v040-publication.yml` manual workflow is limited to the
original v0.40.0 tag/source/run/attempt/artifact/draft IDs. It rechecks original
successful build/acceptance jobs, validates the sealed artifact ZIP digest and
every downloaded file, verifies native source and checksums, and accepts existing
draft assets only when names, sizes and SHA256 match. It never deletes, clobbers,
rebuilds or moves a tag. It uploads only missing assets, then obtains genuine
Actions attestations using the pinned action's automatic GitHub workflow SLSA
provenance. Run 49839450181 fixed the draft GET authorization but GitHub rejected
the earlier custom SLSA build type at attestation storage; publication did not
run. General custom-predicate support does not imply arbitrary SLSA build types
are accepted. Never relabel a hand-written original-tag predicate as standard
GitHub provenance to bypass this restriction.

The standard predicate and signing certificate identify the actual reviewed
main recovery workflow, its current commit and manual invocation, not the
failed tag workflow. Recovery verifies and publishes original accepted bytes;
it does not claim to have built them. A canonical `recovery-origin.json` records
the original annotated tag, raw source commit/tree/ordered parents, sealed
run/attempt/artifact ID and ZIP digest, release ID, and all 26 accepted asset
sizes/hashes. This stable record excludes the current recovery invocation so
later reviewed recovery runs need not overwrite it. It is the only additional
release asset (27 total); existing asset bytes are unchanged.

One attestation signs all 11 original archive/checksum/SBOM subjects plus that
origin record together. Before publication, all 12 local files must individually
pass `gh attestation verify` against the recovery signer workflow, current
signer/source commit, main ref, hosted runner and SLSA type. Each verified
statement must have exactly the complete expected subject name/hash set and
the full pinned action's automatic predicate, including repository, workflow,
event, repository/owner IDs, source commit, builder and invocation. Independent
original-input validation derives the origin-record hash; a substituted record
cannot satisfy the atomic signed subject set. A public release, conflicting
asset, different signer, predicate or origin hash stops publication.

The recovery inspector performs read-only operations, but reading an unpublished
draft requires a push-capable repository principal. Its job alone therefore grants
`contents: write` plus `actions: read`; workflow defaults and public-only downstream
jobs remain read-only, and the inspector has no signing permissions. Recovery run
49834409501 demonstrated that a `contents: read` GITHUB_TOKEN could validate the
sealed/native inputs but received HTTP 403 at the draft release GET. The earlier
39 synthetic tests and owner-authenticated local inspection did not exercise that
live integration-token permission boundary. Workflow permission regression checks
protect the grant and its scope. Run 49839450181 subsequently demonstrated the
draft-read permission live; that success does not establish attestation storage
or public-release authorization. The earlier 39 synthetic tests did not cover
either live provider boundary.

Homebrew and Windows package recovery jobs depend on successful recovered
publication and consume the original accepted artifacts/manifests. Homebrew's
normal tag-push context remains mandatory on its normal entrypoint; the explicit
recovery entrypoint validates its original run and actual manual recovery context
without pretending the recovery event is a tag push. After public readback succeeds,
the publisher emits its signer invocation and exact main acceptance IDs through
a job output. A Homebrew-only rerun in that original recovery run checks the
successful original publisher, recorded historical gates, public accepted bytes
and all 12 original-invocation signatures, without requiring its source to remain
current main. It cannot republish, and a new dispatch cannot adopt that receipt.
Missing outputs or an unsuccessful publisher require individual inspection,
especially if public edit may already have committed. Retry a failed downstream
job separately after inspection; never rerun the original tag build/publisher to
manufacture an attempt-2 candidate set. Do not execute recovery until its code,
signer identity and workflow have passed review and merged to main.

Artifacts and evidence are scoped to run attempt. A failed-jobs-only rerun that
retains an earlier attempt's successful architecture cannot satisfy a later
attempt's aggregate evidence check; this fails closed instead of mixing files.
If a retry is separately authorized, rerun the complete candidate acceptance
set and preserve both attempts. There is no retry automation or paid fallback.
Scheduling/capacity cancellation remains non-success; do not change labels or
claim skipped native execution passed to satisfy a gate.

## Infrastructure classification and verification

`runner_id=0`, empty steps, and explicit hosted acquisition/capacity annotations
mean the provider did not run tests. This is infrastructure failure, distinct
from a test regression after execution starts and from deliberate cancellation.
It neither proves a code regression nor supplies native acceptance. Raising a
job execution timeout does not reserve a host or repair acquisition capacity.

Offline controls in `scripts/release/test_acceptance.py` exercise job result
states, missing/tampered candidates, architecture/minOS/dylib/source/run/hash
mismatches, incomplete/failed tests/E2E, and command/host refusal. Synthetic
Mach-O fixtures exercise parsers only; they are not native execution evidence.
`scripts/cicontract` checks event routes and publication dependencies and uses
unsafe DAG mutations as negative controls. Actual Intel cross-build/native and
both native acceptance modes still require fresh real macOS runner evidence.
Real Git depth-one merge/root controls also protect raw-object parent retention,
parent order, replacement-ref isolation and rejection of equally wrong metadata
in both architecture candidates.

Official references checked 2026-12-16:

- [Standard runners](https://docs.github.com/en/actions/reference/runners/github-hosted-runners)
  and [macOS15 GA](https://github.blog/changelog/2025-04-10-github-actions-macos-15-and-windows-2025-images-are-now-generally-available/):
  standard `macos-15` arm64 and `macos-15-intel`; changing image does not guarantee capacity.
- [Required status checks](https://docs.github.com/en/pull-requests/how-tos/merge-and-close-pull-requests/troubleshooting-required-status-checks):
  workflow path skips can stay pending; conditional job skips must not mask a failed dependency.
- [Apple cross-architecture builds](https://developer.apple.com/documentation/apple-silicon/building-a-universal-macos-binary)
  and [Go CGO](https://go.dev/cmd/cgo/): build/link evidence is separate from target execution.
- [GoReleaser skip publishing](https://goreleaser.com/quick-start/)
  and [GitHub release CLI](https://cli.github.com/manual/gh_release_create).
