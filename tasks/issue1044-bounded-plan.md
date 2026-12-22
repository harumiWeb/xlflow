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

## Implemented control (2026-12-22)

Producer `522ded7fbb04dae43216380e3c865e175ed6f483` runs three existing pinned sites in two source files across six profiles. Linux Go1.27.5/parser0.18.0 executes exact runtime bd873721 for both sides of a same-runtime control: two cold passes and one resolver-warm pass have identical 18-row SHA256 `58c3fc4301895b04d8bdfb9bb938de4ef01567e9e5088cc1964e47436c56ef89`. Twelve project positives and six explicit incomplete/unknown rows remain. All 497 corpus file hashes, covering 16 licensed projects / 378 VBA sources plus snapshots/provenance, are unchanged. Private raw is retained under `tmp_workspaces/issue1044-bounded-20261222/`.

This is not a catalog before/after, full semantic gold, or performance comparison. The current runner also retains the separate actual 200-query lexical stream required by its seal contract. Missing exact canonical anchors fail the run; this initial implementation does not claim all 24 historical gold sites or all candidate expressions are supported.

## Issue1049 retained timeout: bounded diagnosis plan only

The issue records Windows/Linux five-minute timeouts at old 76faeba0/7e13fec4 before the edit/reuse assertion. The exact retained stack/profile raw paths could not be located by this lane or the coordinator. The available 90-second reference-fixture retry stack belongs to another test and must not substitute for them. Cause remains unknown.

Current `TestIssue494BodyEditReuses1199ProcedureArtifacts` constructs 1200 procedures (1199 reuses after one edit) and calls initial `DiagnosticsContext(context.Background())` before edit/reuse checks. The harness also has an independent checkpoint-cancellation control. A future isolated diagnostic should mark fixture/index/initial-diagnostics/edit phases, first validate cancellation and stack capture with a small controlled source, and allow one precompiled-process initial-phase probe with a hard short budget and stack capture at expiration. Record cancellation/timeout as infrastructure evidence, not a passing reuse assertion. Do not run this plan now, raise the original timeout, skip the retained test as a fix, or claim regression neutrality; schedule exact original-case diagnosis separately only after the bounded capture path is validated.

## Review 6450245128 correction plan

- Save formal review, outside comments, all threads, and summary7929779289. Confirm three findings against producer/reader and existing contracts before changing code.
- Reject noncanonical slash-relative file spellings before bounded keys/duplicates/parse. Require exact filesystem spelling, keep supplied selection bytes hashed unchanged, and preserve different ranges in the same canonical file.
- Emit bounded evidence contract 2, explicitly rejected by contract-1 readers; current reader accepts valid bounded-2 pairs and continues reading full-1, historical unversioned, and retained bounded-1 evidence. Never rewrite old seals. Prove old merge-base reader refuses new bounded seals, new reader refuses cache-mode mismatches, and compatible same-mode pairs succeed.
- Preserve already-correct incomplete/unknown external-call producer reasons through aggregation. Repair legacy misclassified rows as before; do not infer syntax damage from omitted bounded project files.
- Use focused before-fail/after controls, then only the existing Linux three-site/eighteen-row acceptance if new producer/seal attribution requires it. Retain all earlier raw, hashes and parser-series boundaries. No ten-sample/performance, full gold, oracle, or retained-timeout execution.

Correction result: producer `a01add58eb1c1a97c6d9ff34e3e5078647270e18` emits bounded contract 2; full mode stays on 1. Windows/Linux focused Go and Python11 controls pass, including the pinned merge-base reader rejection and current-reader same-mode acceptance. Actual Linux cold/cold/warm acceptance remains 18 rows with unchanged raw SHA256 `58c3fc4301895b04d8bdfb9bb938de4ef01567e9e5088cc1964e47436c56ef89`. Actual old-reader / mixed-cache / mixed-contract comparisons reject the new artifacts. Prior producer522ded7f artifacts and all497 corpus hashes remain unchanged. Private correction evidence is under `tmp_workspaces/catalog-metrics-review6450245128/`; this reacceptance is not a catalog effect, diagnostic gold evaluation, or statistical performance result.

## Review 6451595971 correction plan

- Save the formal/outside/threads/reactions/summary/status originals and validate both findings. Export collection scope and exact input seal/raw identities into standalone summaries and both comparison inputs; include selection/reference/cache/project-completeness fields and preserve missing historical fields as unknown. Do not infer full/bounded scope from filenames, contract 1, or absent fields.
- Replace test-time Git history reads with an immutable, byte-exact checked-in historical reader fixture. Pin source revision/path/SHA256 and retain MIT attribution/license. Test source-archive/no-Git/no-network operation without downloading historical objects.
- Preserve full1/bounded2 and historical compatibility/correction behavior, mode-pair rejection, and empty-gold unavailable. Re-aggregate the retained 18-row evidence with the new reader rather than recollecting unchanged canonical inputs. Keep producer/runtime attribution and all corpus hashes intact; no performance/full-gold/oracle/1199 execution.

Correction result: reader source `8f9d1c16b34551fd99dad58ce8cf5f65d18756ca` exports explicit scope and both input identities. Windows/Linux Go and Python12 pass; the Git source archive passes Python12 on Windows with Git absent from PATH, and on Linux with no Git metadata/PATH and an isolated network namespace (only loopback). The byte-exact MIT fixture hash is `448e779d8b2ab79a33b5e30dfdbc413f90577f55aa792828d36c2982c8f7e22c`. Retained producer a01add58's 18 rows/seals were re-aggregated without recollection, and exported identities still name a01add58 / runtime bd873721. All497 corpus hashes and prior artifact hashes remain unchanged. Private evidence: `tmp_workspaces/catalog-metrics-review6451595971/`. No new statistical performance, diagnostic gold, oracle, or timeout evidence.
