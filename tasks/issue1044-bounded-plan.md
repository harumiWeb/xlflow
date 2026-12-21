# Issue1044 bounded research follow-up

Base: bd8737214dd6728ef4b8b7c034fcb41e84b870f6. Parser is now v0.18.0; old v0.15.0 evidence retains its original attribution.

- Audit #1044/#1049 acceptance separately for lexical presence, canonical binding, diagnostic gold, authoritative references, oracle, and performance.
- Add a developer-only bounded entry point using existing gold-site pins and existing ProcedureIR/project resolver/semanticrefs. Preselect and budget source files before parsing; never call full project discovery/materialization and then filter output.
- Incomplete project context remains explicit. Preserve missing inventory, unverified external/host, ambiguous, unsupported/unobserved, and bounded-context negatives; never infer library from prefixes or namespace absence.
- Keep source/snapshot/manifest and production binder/catalog/schema unchanged. Validate the entire corpus inventory/hash tree read-only and record selected source hashes, parser/toolchain/reference hashes, cache mode, producer/runtime/catalog SHAs, and raw/seal digests.
- Add focused controls proving unselected poison/large files are not parsed, invalid selections fail before any parse, known project/local positives and missing/unsupported reasons are retained, and selection/mode changes cannot be paired silently.
- Run only small Linux correctness/repeatability controls on identical baseline/target runtime bytes. Cold/warm labels describe actual resolver reuse, not ten-sample performance evidence. No Full LSP, long stress, COM, or VBE.
- Inspect existing 1199-procedure timeout artifacts/harness before proposing one bounded diagnostic; retain the acceptance blocker if exact stacks/profiles are unavailable. Do not extend timeouts or skip the original test as a fix.

Unmet acceptance stays explicit: whole-project binding for selected-file research, lint/analyze/LSP gold recollection, authoritative corpus reference inventories, language oracle, statistical cost comparisons (ten serial samples/mode), and retained timeout disposition.
