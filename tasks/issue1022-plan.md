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
