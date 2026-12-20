# Issue #1022 semantic references

Base: e01d6733cd94e39ef1fb433248d61a0525c93995 (fresh origin/main).
Metadata ownership: #1023, dispatch ctx_242b3f23fc19; no catalog/load edits here.

- [x] Preserve CLI lint/analyze and editor baseline for the original example and inspect IR access gaps.
- [x] Confirm shared reference inventory, namespace coverage and tri-state resolver API.
- [x] Run known oracle controls and focused accepted/rejected reference cases sequentially; stop on infrastructure failure.
- [x] Extend reusable semantic reference facts and resolution; preserve assignment/loop VB029 and conservative incomplete states.
- [x] Integrate the tested metadata commit and align lint/analyze/LSP consumers, ranges and cache invalidation.
- [x] Verify semantic regressions, corpus and same-machine incremental performance; update registry/spec/user documentation.
- [x] Commit and create dependent English Draft PR #1038 with validated read-back; retain fixed base/head, executed evidence and remaining limits in the final report.

Project completeness and reference inventory completeness are separate. A missing
name in partial metadata is incomplete, never proof of undeclared status. The
portable baseline must prove supported version/reference coverage before it can
close the original unqualified-typo acceptance criterion.

Verified synthetic exhaustive metadata enables all four original diagnostics on
lint/analyze/editor. Actual portable metadata remains partial: only existing
assignment detection is blocking; expression misses produce incomplete warnings.
Actual VBE accepted/rejected observations are retained separately and expression
oracle pairs remain unbound until suitable external coverage exists.

Metadata source dependency is `fb422741071ca8471431638c12aab562d2ec5136`.
Focused consumer race and final dependency smoke passed. The atomic corpus
update added only the analyze counterpart of the existing lint VB029 at
`stdObject.cls:616:7`; final read-only corpus verification passed. Same-machine
base/head comparisons completed all eight analyzer modes (one sample each)
and six LSP cases (three samples each). Timing/allocations are evidence for the
recorded measurement SHAs, not a no-regression verdict for later corrections.

Final range audit reproduced a VB029 analyze UTF-16/CLI byte-column mismatch
after Japanese text. VB029 now keeps byte columns in lint/analyze and uses the
existing UTF-16 conversion in editor adapters. CLI multiline/Unicode token
checks and production LSP range checks protect both projections.

## Final-head performance follow-up

- [x] Audit CI and actual review feedback; distinguish Draft review skips from actual review.
- [x] Attribute cold-hover allocation variability with paired profiles, allocation-window counters and ready-state controls.
- [x] Measure edit diagnostics and explicit partial/exhaustive reference paths with verified diagnostic counts; include reference loading/index construction.
- [x] Record selected comparison scope and disk-reference restart limitation; retain final report/PR read-back and pending CI/correction review as separate gates.

Independent review found the sibling-only publication gap. The regression now
keeps Main unedited across Helper Public/Private changes and unsaved close.
Reference-aware refresh no longer depends on the VBA237 setting, and relative
dependency paths are resolved against the project root for open callers.
Existing incomplete/recovery, stale-generation and cancellation regressions
remain part of the focused race check. Disk reference/config/catalog changes
still require server restart; this work does not implement hot reload.

## Owner-approved local metadata portability acceptance

- [x] Receive the producer's actual workbook reference inventory and audited namespace coverage tied to immutable output digests; keep generated metadata private.
- [x] Verify identical metadata bytes on Windows and WSL Linux, with exact authored references and no consumer-side COM collection.
- [x] Exercise the original reads, neighboring valid constants/qualified types, and no-inventory/unknown-version/partial/broken/digest-mismatch fail-open controls through real CLI and stdio LSP.
- [x] Connect new oracle observations only when real generated coverage and accepted negative controls justify binding; retain unresolved acceptance gaps explicitly.
- [ ] Recheck the required performance scope, publish the bounded consumer changes and validated English PR evidence, and audit exact-head checks/reviews separately.

Producer source and COM/VBE ownership remain in the metadata lane. No actual
generated output, reference paths, or private metadata payload may be committed
or uploaded as an artifact. Cross-platform transfer must preserve bytes and
record digest equality before execution. A synthetic namespace cannot substitute
for the actual reference environment in this acceptance gate.

Metadata dependency `89a942d8b46c0b46b8164e7f6958b32fd5751ae6` was normally
merged. The actual five-reference profile and byte-identical Linux transfer
passed 66 surface checks per OS, including all original four diagnostics and
both sides of the four oracle sources. Guards stay incomplete independently
of partial type coverage. Old 6e30 binaries and manifest-free old/new readers
also failed open. These are private-profile acceptance results, not evidence
that the embedded distributable baseline is exhaustive. Default Excel-free
oracle fixtures stay unbound; conditional private-profile binding evidence is
recorded separately. Consumer COM/VBE was not run.

## Fallback inventory adapter and real-load attribution

- [x] Add a reusable JSON-to-semantic-config adapter that preserves healthy exact references and priority, excludes unknown identity/locale/source failures with warnings, and never restores completeness after exclusions.
- [x] Verify normal LCID zero versus missing/null, known/unknown broken references, invalid/empty/versioned input, config round-trip and positive-resolution/absence boundaries.
- [x] Apply converted settings through real CLI/stdio LSP without automatic JSON loading or new CLI/config syntax.
- [x] Profile the retained private v5 checkpoint, identify allocation/CPU ownership and repeated loading versus per-token lookup, and coordinate any producer-owned improvement.
- [ ] Preserve the existing 222-check checkpoint; wait for a new tested producer SHA before claiming renewed metadata acceptance.

## Capture/schema and sort correction integration

- [x] Merge producer capture/schema `4f5b68c3` then sort `5bf9d116` normally; preserve consumer notes and producer ownership.
- [x] Independently check new and old seven-file hashes, transfer the new snapshot unchanged to WSL and apply its exact inventory through the adapter.
- [x] Recheck original/valid/guard/fallback/old-reader contracts and conditional oracle sources without reusing previous checkpoint pass counts.
- [ ] Finish timing/review/Ready gates: compare actual load/edit with the same new snapshot, counts and machine on `c627d2ed` and the integrated consumer head; retain global no-regression and Ready as unproven.

The general modal/stalled-COM termination-bound issue remains outside this
checkpoint. Consumer collection/COM is not needed and must not be started.
