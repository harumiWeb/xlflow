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

`CleanContext` observes the intended directory generation before acquisition,
then revalidates identity and safe ownership under the lease before deleting.
Any successor, including missing-manifest to committed-manifest transition, is
rejected as generation-changed. `Clean` remains a compatible wrapper. Pre-cancel,
failed acquisition and changed identity do not delete files. Cooperative protocol
participants are required: unsupported old binaries are rejected by v2 command
selection; an independently invoked old executable that bypasses this protocol is
not made safe by a new marker. Do not run those binaries concurrently.

## Required controls

Pure IO/process controls cover each staged write, manifest rename, cancellation,
postcommit cleanup warning and recovery; old-generation byte hashes before commit;
reader manifest/inventory/output races and returned-byte ownership; registry without
inventory; Go/C# bidirectional exclusion and independent destinations; Windows/WSL
key parity; clean successor and manifest-free transition rejection; cancellation,
foreign/partial/crashed marker quarantine and unsupported paths/old commands.
No Office payload or COM is required for these controls.
