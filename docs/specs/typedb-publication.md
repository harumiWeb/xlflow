# TypeDB generation publication

This contract supersedes the revision-5 stale-cleanup publication protocol in
portable-metadata.md. Payload envelope schema 2 and manifest schema 1 remain;
catalog revision becomes 6 so older scoped readers cannot adopt new namespace
coverage accidentally. Older flat readers still fail open on nested declarations.

## Commit and inventory binding

Every producer emits `publication: "generation-v1"`, `generation` (32 lowercase
hex characters), and generation-specific library output names/digests in the
manifest. Workbook capture additionally emits `reference_inventory` containing
`output: "reference-inventory.<generation>.json"` and `sha256` of its exact bytes.
Registry manifests omit `reference_inventory`; a leftover inventory never implies
project references and is never selected by a registry or manifest-free reader.
Manifest libraries must never be used to synthesize the project reference list.

`LoadForProject`, `LoadForRuntime` and generated-only `LoadGenerated` require a
valid matching `namespace_coverage.sha256` for every generation-v1 output before
merging it, even when namespace coverage is false. Supplied legacy digests are
also checked; legacy outputs without a digest retain positive compatibility.
Runtime and generated-only selection and digest binding normalize output-name
whitespace identically; every selected manifest output must match its binding.
This also protects imported/edited caches. The publisher emits canonical names,
and captured-snapshot validation retains its stricter canonical-path contract.
`LoadGenerated` uses publication-aware selection and never adds embedded symbols
or adopts an orphan generation. `StatusFor` treats missing required, invalid or
mismatched digests as stale, so freshness cannot bypass a loader's rejection.

Write new outputs, inventory and a temporary manifest in the destination's
filesystem while retaining the previous published files. After validating all
staged bytes/digests and cancellation, replace manifest.json by same-volume rename:
this is the single commit point. Every precommit write/rename/cancel failure leaves
the previous manifest, inventory and output bytes unchanged. Unpublished files may
remain after failed cleanup/crash but cannot be adopted without a manifest.
After commit, cleanup failures produce successful publication plus recovery
warnings, never a false failed-publication result. Preserve current-generation
files; a later matching refresh or explicitly coordinated clean can remove orphan
generation files. This is an atomic visibility contract, not power-loss durability.

New callers use distinct bridge operations `type-db-import-v2` and
`type-db-reference-capture-v2`; an unsupported bridge rejects before COM or output
mutation. Capture requires `reference_capture: "supervised-v2"`, plus matching
generation/publication and inventory path/digest in the response. Do not retry a
versioned operation through an older command. The legacy registry command remains
registry-only on the new bridge and publishes revision 6; older readers warn/fall
back rather than gaining negative coverage. The legacy capture command is rejected.
This is selector compatibility, not a revision-4 request/output compatibility
promise: explicit revision-4 requests are rejected before destination mutation.
The new bridge accepts omitted/current revision 6, and explicit revision 5 only
through the legacy registry selector. A revision-4 CLI needs its matching older
bridge/checkpoint, separately from revision-6 operations; do not bypass the gate
or relabel revision-6 payloads to manufacture revision-4 declarations.

## Validated consumer snapshot

Producer API `typedb.LoadCapturedSnapshot(dir) (CapturedSnapshot, error)` returns
`Generation string`, caller-owned `InventoryJSON []byte`, `Inventory ReferenceInventory`
and `Metadata LoadResult` from the same captured bytes. It requires revision 6,
generation-v1 publication, exact generation-specific basename-only inventory and
output paths and SHA256 digests. Absolute/traversing/symlink/nonregular paths,
missing/mismatched bytes and manifest replacement during loading return an error;
the caller must withhold negative proofs, not silently reopen fixed inventory paths.
It reads each payload once, feeds those same bytes to the decoder/project loader,
and compares real manifest bytes again after loading. Returned byte slices belong
to that call; mutation cannot alter a subsequent call or the immutable symbol index.
The library digest remains `namespace_coverage.sha256` (no second top-level library
digest field). Digest verification applies even when namespace coverage is false;
coverage evidence/contract remain a separate assertion. Inventory's own digest is
`reference_inventory.sha256`. Missing/null major, minor or LCID, broken/unavailable
sources and invalid identities are excluded from Inventory and force Complete=false;
null LCID is never reinterpreted as locale 0. Metadata uses that same conservative
Inventory, so adapter and snapshot metadata cannot gain a negative proof from nulls.

Revision-5 private generations are rejected by this snapshot API, not silently
upgraded or rewritten. The legacy byte-only adapter still parses those inventories;
the revision-6 loader treats the old manifest as stale and falls back conservatively,
so this does not preserve its old local namespace proofs in a new binary. Preserve
the matching older binary/checkpoint for historical acceptance, or capture a separate
revision-6 generation for new snapshot acceptance. Registry manifests return an explicit
inventory-unavailable error even when an old sidecar exists. Handwritten TOML and
legacy adapters remain separate consumer-owned paths; no parser/LSP change is made
in the producer lane.

## Destination coordination and clean

Publisher and clean take the existing common coordination protocol with resource
scope `type_db_directory` and the same canonical path/key. Its marker is outside
the deleted directory. Windows uses the verified fixed local volume namespace;
WSL uses only the verified corresponding drive mount/key. UNC/network/unverified
aliases and unsupported case aliases fail closed. Native local file workflows do
not probe Windows. C# acquires common before its legacy named mutex, releases in
reverse order, and never infers marker authority from PID/age. Busy/quarantined
markers require cancellation or explicit offline recovery after writers stop.
Write access to the destination alone is insufficient: Windows/WSL participants
also need their shared fixed-volume `.xlflow-coordination-v1` namespace to be
usable, including creation and removal of their own markers. Native Linux uses
the verified sibling `.xlflow-typedb-coordination-v1` namespace. Provision these
permissions as an explicit deployment prerequisite. Denial fails closed without
elevation, alternate-root or destination-only fallback. If named acquisition
fails and common-marker removal also fails, the acquisition error includes the
retained marker and recovery details; successful rollback preserves the original
error unchanged.

Publication writes through the canonical destination returned by its common
lease, including the named lease and manifest commit, rather than re-resolving
the original alias after acquisition. This prevents an alias retarget from
redirecting this publication. It does not isolate a canonical ancestor against
an uncooperative same-privilege actor changing the filesystem tree.

`CleanContext` observes the intended directory generation before acquisition,
then revalidates identity and safe ownership under the lease before deleting.
The final selected path must be a real directory, not a symlink, junction or
other nondirectory endpoint; this is checked before acquisition and again under
the lease. Final aliases are refused without deleting either the alias or its
target. Select the canonical directory explicitly to clean that target. Sharing
a canonical lease key with an alias does not authorize selecting its target for
recursive deletion. Ancestor canonicalization and publisher alias coordination
remain unchanged; this is not isolation against uncooperative filesystem races.
The observation binds manifest bytes (the immutable generation commit point),
entry names and regular-file metadata. Clean does not read output/inventory
payload bodies, so a delete-capable operator need not read those payloads.
Listing/traversal, reading the manifest, deletion and access to the shared
coordination namespace remain required. This is a cooperating-generation check,
not byte-for-byte attestation of uncooperative same-generation payload edits.
Any successor, including missing-manifest to committed-manifest transition, is
rejected as generation-changed. `Clean` remains a compatible wrapper. Pre-cancel,
failed acquisition and changed identity do not delete files. Cooperative protocol
participants are required: unsupported old binaries are rejected by v2 command
selection; an independently invoked old executable that bypasses this protocol is
not made safe by a new marker. Do not run those binaries concurrently.

If the manifest or coordination namespace is inaccessible, clean remains fail
closed. An operator must restore the required access, or stop all participants
and follow an explicit offline removal/recovery procedure. Do not infer that a
destination-only delete permission authorizes a new lock root or deletion of a
foreign/quarantined marker. Provisioning the shared namespace is an operational
prerequisite, not an automatic privilege-elevation step.

## Required controls

Pure IO/process controls cover each staged write, manifest rename, cancellation,
postcommit cleanup warning and recovery; old-generation byte hashes before commit;
reader manifest/inventory/output races and returned-byte ownership; registry without
inventory; Go/C# bidirectional exclusion and independent destinations; Windows/WSL
key parity; clean successor and manifest-free transition rejection; cancellation,
foreign/partial/crashed marker quarantine and unsupported paths/old commands.
No Office payload or COM is required for these controls.
