# Binary Homebrew release contract

Public formula versions are inferred from their official stable Release URLs;
do not emit a redundant `version` stanza, which strict Homebrew online audit
rejects. Local `file://` candidate archives retain an explicit version because
their filenames do not encode it. Update/downgrade checks parse only the complete
three-platform set of exact `harumiWeb/xlflow` stable archive URLs, require one
consistent release and reject unknown/incomplete/mixed-version URLs. A legacy
explicit version is accepted only when it agrees with those URLs. Same-version
updates remain exact-content no-ops; format/checksum mutations fail rather than
starting another regeneration loop.

The official tap is `harumiWeb/homebrew-xlflow`. It starts with README, MIT license
and formula CI only. **No formula is installable until the first accepted public
stable release at or above v0.40.0 has produced a reviewed formula PR.** Never
publish fake checksums, nonexistent assets, or a v0.39 macOS fallback.

## Release ordering and trust boundary

1. Build Windows, Linux x86_64 and both native macOS 15 architectures. Each Unix
   build installs its exact candidate archive through a local `file://` formula,
   runs Ruby syntax, `brew style`, `brew audit --strict`, `brew install`, `brew test`,
   and saved-file E2E against the installed binary. Installed bytes must equal the
   candidate binary; native Mac codesign verification must still pass.
2. The existing all-platform acceptance job validates native evidence and all
   checksum manifests. The publication job downloads those accepted bytes,
   stages a draft, uploads and attests under the existing archive/checksum/SBOM
   scope, then makes the release public. Homebrew adds no attestation claim.
3. Only the `publish-homebrew` job, depending on successful `publish`, can propose
   a tap update. It validates the official repository, tag-push context, stable
   semver, expected commit (including annotated-tag peeling), published non-draft
   non-prerelease metadata and exact official asset URLs. It revalidates native
   evidence for the same source/run/attempt, downloads public archives/manifests
   and compares their SHA256 with the accepted local copies before generating.
4. A dedicated cross-repository credential creates `xlflow-vVERSION` and a PR in
   the tap. It never pushes tap main or merges the PR. Review the public URLs,
   checksums and tap CI on native arm64/Intel Mac and Linux before merging.
   Only then is `brew install harumiweb/xlflow/xlflow` available for the first release.

The generator rejects duplicate/malformed/missing checksums, checksum tampering,
unsafe archive members/links, wrong actual Mach-O/ELF architecture, macOS target
other than 15.0 or non-system dylibs, and Linux requirements above glibc 2.39.
It never extracts unchecked archive paths. Version equality is an idempotent
no-op only when the entire formula matches; same-version mutations and downgrades
fail. Existing version branches must contain exactly the expected formula, and
closed PRs need explicit maintainer recovery. Publication is serialized per tap.

## Candidate CI routing

PRs retain the release-script path filter; every main push runs candidate CI so
each current main commit has a producer for the recovery acceptance prerequisite.
`homebrew-ci.py` explicitly plans Intel macOS and Linux candidates for a PR merge
ref, and native arm64 macOS, Intel macOS and Linux for a main push. Unknown
events/refs fail rather than yielding an empty successful matrix. All planned
candidates retain the same build, Ruby/style/trust/audit/install/test, exact-byte
and saved-file checks. An always-evaluated `Homebrew candidate gate` requires the
exact plan plus successful planner and matrix results; failed, cancelled,
skipped, unknown or empty plans cannot pass.

The ordinary macOS PR gate still executes Intel and cross-builds arm64 without
executing it. Thus an arm64 Homebrew installation regression can reach main;
main must execute all three Homebrew hosts and both native macOS suites before
release recovery can continue. Capacity failure on main remains a publication
blocker, not successful acceptance. PR arm64 capacity cancellations from the
previous routing remain failures in history; they are never rewritten as passed.

For the explicit v0.40.0 recovery, `recovery.validate` uses `actions: read` to
require current main equals the actual recovery signer SHA and inspect the
newest official main-push runs of `homebrew.yml` and `macos.yml` at that exact
SHA. It requires completed successful workflows, exact required job sets,
positive runner IDs, expected hosted labels and executed successful native,
Homebrew smoke and aggregate steps. PR-only macOS jobs must remain unexecuted
routing skips; required main jobs cannot skip. Missing, duplicated, foreign,
incomplete or different-SHA inventories fail closed, including pagination gaps.
An older success cannot hide a newer failure. The checker rereads the latest
run identities/attempts and main after the job inventories, rejecting observed
changes. This guard runs before inspecting the draft and again immediately
before missing-only uploads, the attestation action and public-release edit.
Separate API reads and the subsequent effect are not a GitHub transaction:
main or acceptance can still change after the last response, including during
the transition into the attestation action. These checks narrow that interval;
they do not prove atomic authorization. No token permissions are added.

After publication, a Homebrew retry consumes the successful original publisher's
GitHub job output: signer source/run/attempt, release identity and accepted main
run/attempt IDs. It verifies that original publisher job and step succeeded,
revalidates those exact historical main-push gates, checks the public accepted
assets and cryptographically verifies all 12 subjects against the original
signer invocation. It does not require main to remain at that old signer commit.
The output is delivered through the fixed `needs.publish.outputs.publication`
dependency, not manual inputs or a new attestation claim. The existing signed
origin record and the exact subject set are unchanged.

Resume only the failed Homebrew job in the original recovery run after inspection;
the successful dependency output and source are retained on that rerun. A new
dispatch, different signer/run, missing output or unsuccessful publisher fails
closed. This downstream-only path cannot upload, sign, edit or republish a release.
The initial dispatch continues to require a draft and current-main acceptance.
If public edit succeeded but readback or output delivery failed, inspect fresh
release state and arrange individual recovery; no automatic republish or inferred
successful receipt is allowed. Successful unit fixtures are not live proof of
job-output delivery or downstream token authority.

Main candidates are regression evidence for the recovery implementation; their
embedded commit/date and archive hashes can differ from the original tag.
They never replace the sealed, already accepted original release candidates.
The release workflow itself retains both native Homebrew installations on the
exact bytes subsequently accepted and published. Local read-only `inspect`
outside Actions remains diagnostic and does not establish main acceptance or
authorize staging/publication.

## Supported runtime

- macOS 15+ arm64 and x86_64 using the accepted native CGO archives. The binaries
  are ad-hoc signed, without Developer ID or notarization. Homebrew does not turn
  checksum/provenance into Apple approval. Respect Gatekeeper and device policy.
- Linux x86_64 with system glibc 2.39 or newer (Ubuntu 24.04 build/test baseline),
  restricted to systems supported by Homebrew. The formula checks system glibc
  before installation. No Linux arm64, musl/Alpine or older-glibc fallback, and no
  Windows target. Homebrew's own wider platform support does not expand xlflow's
  archive contract.
- Local file workflows only on Unix; no Windows bridge is installed. Native
  Windows Excel remains necessary for VBE compile/run and live UserForm builds.

The formula installs only the CLI, README and license from the checked archive.
`brew test` checks structured version/status, help, workbook creation and lint.
Candidate CI is separate from public installation: it uses local archives and a
throwaway tap; it cannot claim a v0.40 public asset exists. The full formula requires
all three verified archives. The host-only candidate smoke validates the same
generator/install/test logic for each native platform before release.

Current Homebrew requires explicit trust before loading third-party formulae.
Candidate smoke and tap CI use `brew trust --formula` for their single locally
generated/copied formula, after Ruby syntax/style and before audit/install.
They do not trust an entire tap or change trust for unrelated formulae. Trust
failure stops the sequence. Users review the official formula before granting
formula-scoped trust; see [Homebrew Tap Trust](https://docs.brew.sh/Tap-Trust).

## Authentication setup (required before first release)

Use the same secret name as eitango, `HOMEBREW_TAP_GITHUB_TOKEN`, with a separate
tap-scoped credential. The owner registered this secret in xlflow; only its name
and registration metadata were checked. Presence does not prove repository scope
or permissions. Those remain unverified until the official post-release tap job.
Do not read, print or copy eitango's credential, or extract xlflow's secret for a
local/PR permission test.

Create a **fine-grained PAT** owned by the release maintainer, resource owner
`harumiWeb`, repository access **only `homebrew-xlflow`**, with repository
**Contents: read/write**, **Pull requests: read/write**, and implicit Metadata:
read. No Actions, Workflows, Administration or other repository access is needed.
Configure it as repository Actions secret `HOMEBREW_TAP_GITHUB_TOKEN` in
`harumiWeb/xlflow`. Choose an expiry and rotation owner. The ordinary `github.token`
continues to read only the xlflow Release; the tap credential is used only for
explicit tap API calls, never in a remote URL, persisted checkout or logs.

An existing GitHub App is also usable through a separately reviewed installation
token setup with exactly those two tap permissions and that single-repository
installation. The implemented workflow consumes the PAT-shaped secret and does
not silently create an App, broaden installation access or bypass missing auth.

## Recovery

Failure to propose the tap update does not retract the already accepted public
GitHub Release or change Scoop/WinGet. Fix only the cause and rerun the failed
Homebrew job in the original release run while its accepted artifact remains
available. The successful publish job exposes its accepted attempt number as an
output; the downstream job uses that output for both artifact lookup and native
evidence validation, even when GitHub increments the current rerun attempt.
An absent output fails closed. Do not rebuild bytes or rerun publication to replace
assets under an existing version. Expired artifacts need explicit maintainer
recovery from the original accepted public assets and evidence, not a fabricated
acceptance result.

If no formula commit exists after a transient branch-creation failure, delete only
the confirmed empty version branch after review and retry; the script intentionally
fails rather than guessing its contents. If a PR exists with identical content,
retry reports that PR. If it was closed, inspect and reopen deliberately or resolve
the branch/PR under maintainer review. Do not overwrite it automatically.

Before merging an older queued formula PR, compare its version with current tap
main and close superseded PRs. Tap CI installs from the proposed checkout, not
from tap main, and uses public Release URLs. A stable release may be public before
the formula is approved; document this normal package-manager lag truthfully.

Local offline verification:

```powershell
rtk python -m unittest discover -s scripts/release -p 'test_*.py' -v
```

Native candidate formula generation (all three archives/manifests required):

```sh
python3 scripts/release/homebrew.py candidate candidates v0.40.0 /tmp/xlflow.rb
# Output has file:// URLs; never commit it to the public tap.
```

Homebrew API references: [Formula Cookbook](https://docs.brew.sh/Formula-Cookbook),
[tap maintenance](https://docs.brew.sh/How-to-Create-and-Maintain-a-Tap),
[brew commands](https://docs.brew.sh/Manpage). Native candidate evidence remains
governed by [macOS CI acceptance](./macos-ci-acceptance.md).
