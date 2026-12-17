# Issue #1022 semantic references

Base: e01d6733cd94e39ef1fb433248d61a0525c93995 (fresh origin/main).
Metadata ownership: #1023, dispatch ctx_242b3f23fc19; no catalog/load edits here.

- [x] Preserve CLI lint/analyze and editor baseline for the original example and inspect IR access gaps.
- [x] Confirm shared reference inventory, namespace coverage and tri-state resolver API.
- [x] Run known oracle controls and focused accepted/rejected reference cases sequentially; stop on infrastructure failure.
- [x] Extend reusable semantic reference facts and resolution; preserve assignment/loop VB029 and conservative incomplete states.
- [x] Integrate the tested metadata commit and align lint/analyze/LSP consumers, ranges and cache invalidation.
- [ ] Verify semantic regressions, corpus and same-machine incremental performance; update registry/spec/user documentation.
- [ ] Commit, create dependent English PR with read-back and report fixed base/head, executed evidence and remaining limits.

Project completeness and reference inventory completeness are separate. A missing
name in partial metadata is incomplete, never proof of undeclared status. The
portable baseline must prove supported version/reference coverage before it can
close the original unqualified-typo acceptance criterion.

Verified synthetic exhaustive metadata enables all four original diagnostics on
lint/analyze/editor. Actual portable metadata remains partial: only existing
assignment detection is blocking; expression misses produce incomplete warnings.
Actual VBE accepted/rejected observations are retained separately and expression
oracle pairs remain unbound until suitable external coverage exists.
