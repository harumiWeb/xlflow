# Portable catalog developer measurements (#1044)

## Explicit owned-Me query observations

`query-owned-form` is an opt-in developer command. It reads an existing saved
contract-3 run without changing its rows, seal, semantic counts or diagnostics.
It writes a separate version-1 `queries.json` / `query-seal.json` pair. A catalog
member positive is not expression-wide binding, VBE evidence or absence proof.

The repository-owned synthetic `owned-query-p01` fixture is registered with
origin `xlflow-owned-fixture`, the repository MIT license, an exact source note,
and pinned code/designer bytes. It is disabled for ordinary corpus runs and is
excluded from real-project accuracy denominators. To collect its single P01
anchor, both the bounded producer and query reader require the exact
`--fixture-project owned-query-p01` opt-in; the selection cannot mix fixture and
real-project rows. Contract-3 fixture seals retain a separate fixture scope and
the inventory reports source counts by origin. The fixture validates owned-Me
query wiring only; it does not add real-project coverage, FP/FN evidence, VBE
oracle evidence or performance results.

```sh
rtk go run -buildvcs=true ./scripts/dev/catalogmetrics query-owned-form --root . --run /private/semantic-run --sites /private/selection.jsonl --saved-profile-manifest /private/profile.json --out /private/query-run --python-executable /usr/bin/python3
rtk python3 scripts/dev/catalogmetrics/query_evidence.py verify /private/query-run --semantic /private/semantic-run
```

Without `--plan`, every source fact is retained as not-run (nonmember facts are
labeled separately). The existing three incomplete IguanaTex facts remain
outside this capability: bare, conditional and relative With/default receivers
are not converted to Me. The prior failed selection and the derived selection
remain separate. No new gold or diagnostic evaluation is performed.

For the registered fixture, pass `--fixture-project owned-query-p01` to both
commands. The matching contract-3 semantic seal and detached query seal bind the
fixture origin and explicit scope; omitting or changing the opt-in is rejected.
The bounded fixture invocation also requires `--saved-profile-manifest`, so it
cannot emit fixture rows through a legacy profile mode.

An optional `--plan` is a strict version-1 JSON object with these exact fields:

```json
{
  "schema_version": 1,
  "owner": "caller-owned-cohort",
  "lifecycle": 1,
  "generation": 1,
  "component": "CustomerForm",
  "assertion": "explicit-owned-pair",
  "project": "owned-project",
  "code_file": "Main.bas",
  "code": { "path": "code.bas", "sha256": "EXACT_CODE_SHA256" },
  "designer": { "path": "designer.frm", "sha256": "EXACT_DESIGNER_SHA256" },
  "provenance": { "path": "provenance.json", "sha256": "EXACT_PROVENANCE_SHA256" },
  "notice": { "path": "NOTICE.txt", "sha256": "EXACT_NOTICE_SHA256" },
  "code_version": 1,
  "designer_version": 1,
  "code_uri": "",
  "designer_uri": ""
}
```

The SHA strings above are placeholders, not valid executable input. Paths are
canonical relative paths from the plan directory. `code_file` is the exact
logical selected source path. Its bytes must match the original semantic
source digest and the same saved profile/cohort; a different source requires a
new query selection. Pair source and notices remain private inputs.

The pinned provenance is another strict JSON object: `schema_version: 1`,
`source_role: "source-owned-explicit-form-pair"`,
`ownership_assertion: "caller-provided; not authenticated"`, and the exact
`code_sha256`, `designer_sha256`, `notice_sha256`. Notice and provenance pins
record supplied evidence; they are not legal or ownership authentication.

The producer must already own the separate form code `.bas` / raw Designer
`.frm` relationship. Names, matching digests, event-only associations and catalog
records cannot create it. A1 validates current revisions and detached syntax;
conditional sources are rejected. A request owns a fresh view/facade and closes
it after queries. No shared loader, watcher or diagnostic API opts in.

Only actual AST member occurrences with initial `Me.control` or complete literal
`Me.Controls("control")` receivers can call the existing A1 and scoped member
API. Computed keys, aliases, default owners, scalar hops and unknown controls
stay not-run. Missing/False PredeclaredId retains the existing Me capability but
never supplies default-instance authority. Explicit Me does not borrow a local
shadow or another form's controls.

The saved decoder/selector and reference-scoped embedded DB are reused; no
generated TypeDB or compatibility namespace is substituted. Partial metadata
misses are unknown. Query records have a separate denominator, and positives
are never added to semantic resolved counts. The detached seal binds the exact
semantic seal/raw, query implementation revision, plan and query bytes; an old
semantic seal does not certify a later query execution. Existing contracts 1/2/3
and their readers retain their meanings. FP/FN stays unavailable and oracle0.

The detached verifier checks structural consistency and recorded digests; it
trusts the producer for owned-pair project/file attribution, revision, AST and
request-lifetime validation and does not independently replay those checks or
authenticate ownership.

Inputs must be caller-controlled and stable while read. Pins and regular-file
checks do not provide OS ownership, exclusion or concurrent-mutation guarantees;
the deferred filesystem hardening in #1084 is unchanged.

This directory owns evaluation infrastructure only. It does not change catalog
outputs, the runtime binder, production configuration, or corpus snapshots.

The collector reuses `corpus.MaterializeThirdPartyProject`, canonical
`ProcedureIR`, `BuildProjectResolver`, `ResolveView`, and `semanticrefs.Resolver`.
It retains every collected type reference, value access, call and member
expression, including unresolved and unsupported sites. Rows are IR facts, not
deduplicated source tokens: a receiver access, enclosing call and member
expression have separate identities and denominators.

## Interpretation

- `no-reference` has no saved reference inventory. It does not substitute the
  compatibility database or infer references from the corpus host profile.
- `portable-only` is a **counterfactual** exact `PortableReferences` selection,
  not an authoritative reference list recovered from the original project.
  The reordered, broken, unknown-identity and wrong-version profiles are also
  counterfactual. Their complete reference lists do not make namespaces complete.
- `canonical_binding` preserves the canonical result. Local/project matches,
  external value positives, external type queries, and unsupported member/call
  binding remain distinguishable by `measurement`, `fact`, `scope` and `bound_kind`.
- A type-reference row is an external type query, not proof that project types
  were fully bound. A `builtin_like` call is not a library binding. The collector
  does not implement receiver inference or another member/default binder.
- For calls, canonical `external` also includes unchecked external-like, host
  and `Me` receivers. It remains `canonical_binding=external` but is classified
  as `incomplete` with `library=unknown`. Only `matched` calls count as confirmed
  project bindings. External value positives still require the existing explicit
  catalog query; the call placeholder alone supplies no library identity.
- `namespace_complete`, `reference_list_complete` and
  `project_binding_complete` are independent evidence fields, never empirical
  hit rates. Namespace completeness currently describes the whole selected
  view, conservatively; no individual library is promoted to exhaustive.
- Library identity comes from an actual resolver result or a reviewed ledger
  source. Name prefixes never supply identity or negative evidence.
- `demand_library` and `kind` are fixed source/ledger cohorts; `library` and
  `bound_kind` report the current resolver observation. Aggregation never moves
  a previously unknown demand out of its denominator when a catalog starts to
  recognize it. Reviewed source spellings still do not prove project references.
- Unknown/unsupported sites remain in occurrence and unique denominators.
  Unknown unique identities retain file/project context, rather than pretending
  every `obj.Value` belongs to the same library/type. Unique state counts can
  overlap when the same symbol has different binding contexts.
- Missing inventory, unknown identity/version/LCID, broken references, partial
  namespaces, unreferenced libraries, unsupported implicit/default/With binding,
  late binding, conditional/recovered syntax, ambiguity and unavailable host
  metadata are evidence limitations. A composite unresolved reason is deliberate
  when the shared resolver does not expose enough detail to distinguish causes.

## Linux baseline and target

The developer-only `bounded` entry point accepts a subset in the existing
`gold.jsonl` site format. It preselects at most 32 sites / eight files / 256 KiB
**before parsing**. It never discovers/materializes whole projects. Exact
anchors with no canonical fact fail the run rather than disappearing from the
denominator; same-range IR facts retain their multiplicity. Duplicate anchors
are rejected. File paths must already use canonical slash-relative spelling
and exact directory-entry case; aliases such as `./Main.bas` are rejected,
not rewritten before hashing. Selection digest, duplicate keys, and row matching
therefore use the same accepted identity. Distinct ranges in one file remain
valid. Manifest classifications retain document/form module kinds.

```sh
rtk go run -buildvcs=true ./scripts/dev/catalogmetrics bounded --root . --source-sha SOURCE_SHA --sites selected-sites.jsonl --cache-mode cold --out /tmp/selected-cold
```

Only selected-file declarations are available to the existing project resolver;
`project_binding_complete` is always false. Known matches remain positives,
unqualified external names can remain incomplete because project files were
omitted, and absent outcomes are not promoted from partial project context.
No separate binder or diagnostic evaluation is introduced. `gold-results.json`
is empty (FP/FN unavailable); the fixed 200 lexical workload runs separately to
retain the existing seal's actual lexical-stream digest contract.

`cold` uses a fresh resolver per profile/project. `warm` performs an unrecorded
selected-fact pass before the recorded pass on the same resolver. These labels
describe resolver reuse, not controlled OS/page caches or statistical timings.
The seal records mode/selection/reference hashes and selected document hashes;
comparison refuses mismatched selection/mode/cache/reference contracts. Whole
corpus inventory and source/snapshot hashes remain read-only provenance checks,
not whole-corpus parsing. The stale-executable guard still requires a clean
independent clone and the pinned runtime/collector objects described below.

Bounded producers now emit **evidence contract 2**. The merge-base contract-1
reader rejects this version rather than certifying an unsupported cold/warm
pair. Current readers require bounded mode/selection/reference/cache fields,
accept compatible contract-2 pairs, and reject mixed versions or cache modes.
Full-corpus production stays on contract 1. Historical unversioned/full-1 and
retained bounded-1 artifacts remain readable without rewriting their seals;
retained bounded-1 pairs still require the updated reader's pairing checks.
Aggregation preserves already-incomplete/unknown external-call producer reasons,
including bounded context versus actual syntax recovery; the historical repair
of misclassified resolved/project external calls remains active.

Standalone summaries export `collection_scope` and `input_identity`; comparison
reports export both under `inputs.before` and `inputs.after`. Scope includes
recorded collection mode, project completeness, selection/reference profiles and
cache mode. Identities include the original seal-byte SHA256, verified raw
digest, producer/runtime revisions, input hashes and toolchain. The aggregation
implementation's own SHA256 is also recorded. Missing historical fields are
`unknown`, without inferring full/bounded scope from contract 1 or filenames.
Per-project completeness records are retained when present; absent overall
completeness is not fabricated from them.

Historical reader compatibility tests use the immutable MIT-attributed fixture
in `testdata/`, with revision and byte hash pinned. They work in source archives
and shallow/no-Git checkouts without fetching historical objects or networking.

Use an independent native clone whose `.git` is a **directory**, not a linked
worktree's `.git` file. Fetch both the pinned collector commit and each requested
runtime/source commit into that clone before preparing the clean measurement
checkout; `--source-sha` and the compiled-revision checks require those objects.
A Windows worktree's `.git` file may also contain paths unusable by Linux.
Keep the same collector files on both runtime revisions. The collector
rejects differences between `--source-sha` and runtime/catalog/corpus files.
Build from a clean pinned Git commit. Embedded-catalog build provenance is also
checked, so switching `--root` to a target cannot relabel a stale executable.
It allocates a new workspace parent and empty generated-cache directory per run,
never reads the ambient Windows cache and never invokes Excel, COM or network.
Output directories must not already exist. All repository shell commands use RTK.

The independent startup controls used collector `c38d374c` and source `c766ef18`.
On Windows Go 1.26.12, Go's VCS root discovery requires a `.git` directory: a
clean linked worktree can omit VCS settings even with `-buildvcs=true`, so the
guard rejects missing provenance before profile validation or output creation.
This does not demonstrate a dirty checkout. Independent clones on Windows Go
1.26.12 (built through `scripts/dev/go.ps1`) and WSL Go 1.27.5 recorded the correct
revision and `vcs.modified=false` with explicit stamping; unstamped runs were
rejected. An executable built in the independent clone also passed provenance
checks against the matching linked root. These controls stopped deliberately at
an invalid profile: they did **not** collect IR, write a seal, or exercise LSP.
They do not establish linked-worktree support across Go versions. Keep the guard
unchanged and build in the independent clone.

```sh
rtk go run -buildvcs=true ./scripts/dev/catalogmetrics --root . --source-sha c766ef18 --gold scripts/dev/catalogmetrics/gold.jsonl --out /tmp/metrics-before-a
rtk go run -buildvcs=true ./scripts/dev/catalogmetrics --root . --source-sha c766ef18 --gold scripts/dev/catalogmetrics/gold.jsonl --out /tmp/metrics-before-b
rtk python3 scripts/dev/catalogmetrics/aggregate.py /tmp/metrics-before-a --out /tmp/before-summary.json
rtk python3 scripts/dev/catalogmetrics/aggregate.py /tmp/metrics-before-a --after /tmp/metrics-before-b --out /tmp/determinism.json
```

After the catalog lane supplies its exact target SHA, replay with that runtime
and the **same** collector, toolchain, parser, corpus and reference profiles:

```sh
rtk go run -buildvcs=true ./scripts/dev/catalogmetrics --root . --source-sha TARGET_SHA --gold scripts/dev/catalogmetrics/gold.jsonl --out /tmp/metrics-after
rtk python3 scripts/dev/catalogmetrics/aggregate.py /tmp/metrics-before-a --after /tmp/metrics-after --out /tmp/changed-sites.json
```

The seal retains exact runtime SHA, compiled Git revision, collector HEAD and tree digest, Go/OS/arch,
parser tags, source SHAs and module sums, manifest/corpus/metadata digests, profile
inventory including identity/version/LCID/order, project completeness, and raw
digest. Output contains no timestamps, absolute temporary paths or timings.
`inventory.json` validates licensed source counts and provenance. Never refresh
sources or snapshots to accommodate a measurement delta.

The corpus manifest also records one disabled repository-owned fixture project.
Inventory output separates `tree-sitter-vba` and `xlflow-owned-fixture` counts;
the fixture's two source files do not revise the historical real-project
16-project/378-source baseline or the 1199-procedure performance target. The
origin validator and sync operation accept only the fixed P01 ID, source path,
destination, provenance, source note and pinned code/designer hashes. Sync
verifies the repository-local source and staged destination byte-for-byte; it
does not resolve arbitrary fixture paths or use an upstream tree-sitter label.

## Explicit saved-incomplete profile (bounded only)

Both collector entry points accept `--python-executable` as an explicit
developer-only choice of one Python 3 executable path or command. The default
remains `python3`; it never falls back to another interpreter. An explicit
choice is checked with `--version` before collection and must report Python 3
(for example, `Python 3.12.10`). Empty values, startup failures and other version
responses fail the run. Pass a path containing spaces as one shell argument;
do not include arguments such as `-3` in the executable value. For PowerShell:

```powershell
rtk powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\dev\go.ps1 run -buildvcs=true ./scripts/dev/catalogmetrics bounded --root . --source-sha SOURCE_SHA --sites selected-sites.jsonl --saved-profile-manifest profile.json --python-executable 'C:\Program Files\Python312\python.exe' --cache-mode cold --out selected-cold
```

Use the actual installed path, not this illustrative path. This option records
the version in the existing `python_version` seal field, not a private executable
path. The same selected interpreter runs the full collector's gold probe; its
version stamp and processing command share one selection. This does not alter
the evidence schema or reference completeness. It does
not install Python or modify PATH, Store aliases or system configuration. The
Linux CI test job runs the catalogmetrics Python unittest discovery alongside
the existing evidence-reader checks; it adds no Python package dependency.

`bounded --saved-profile-manifest profile.json` opts into one caller-asserted
source cohort and one **source-owned synthetic** saved inventory. It replaces
the six counterfactual profiles for that invocation only. Without this flag,
bounded contract 2 and its six profiles are unchanged; full collection remains
contract 1. An explicitly empty or missing manifest is an input error.

Operators must own/control the input files and their containing directories and
keep all inputs and completed evidence bundles stable while collecting or reading
them. Caller provenance assertions, canonical path spelling, pre-open regular-file
checks and content digests do not authenticate OS ownership, exclude other writers
or guarantee unchanged inputs throughout a run. Concurrent filesystem-change
protection remains unimplemented; this developer workflow does not establish an
OS sandbox, atomic pathname/handle identity or time-bounded I/O guarantee.
Future defensive input guarantees are tracked separately in
[#1084](https://github.com/harumiWeb/xlflow/issues/1084).

Use the templates in [examples](examples/) after replacing every placeholder.
They are documentation examples, not captured evidence or runnable fixtures.
The manifest is strict UTF-8 JSON, schema version 1 (64 KiB maximum):

- `profile_id`: 1–64 ASCII letters, digits, underscores or hyphens.
- `cohort_revision`: the full Git commit containing the selected source blobs.
  It is separate from each run's `--source-sha` runtime/catalog revision. Each
  selected file must match both its declared hash and that cohort commit blob.
  The supplied object must itself be a commit, rather than a tree or annotated
  tag; its exact SHA is retained. Each source object must be a blob of the
  selected file's byte size before its content is read, then its digest is checked.
- `selection_sha256`: SHA256 of the exact `--sites` bytes.
- `cohort`: one existing project ID, the literal
  `explicit-owner-asserted-saved-pair` assertion, and the exact selected-document
  path/hash set. The existing 32-site, eight-file, 256 KiB source limits apply.
  Project IDs follow the corpus grammar `[a-z0-9][a-z0-9._-]*`, including dots,
  without the separate `profile_id` length restriction.
- `inventory`: canonical manifest-relative path, exact-byte SHA256,
  `origin=source-owned-synthetic`, and a path/hash `provenance_record`.

The provenance record is also bounded to 64 KiB. Its schema version is 1; it
names a producer/revision, fixture revision/hash, nonempty modification notice,
the literal `ownership_assertion="caller-provided; not authenticated"` and
`source_role="synthetic-stored-reference-snapshot"`, and one to eight nonempty
license evidence files with exact hashes (each at most 256 KiB). License paths
are relative to the provenance record. Inventory/provenance paths use canonical
slash spelling and exact directory-entry case. These checks bind supplied bytes
and assertions; they do not authenticate ownership or certify licensing rights.

The adapter reads at most the existing saved-review limit of 192 MiB and calls
`DecodeReviewedInventory`, `ConfigFromSavedInventory` and `Inventory`. It does
not open a workbook, resolve reference paths, write TOML, acquire TypeLibs or use
ambient generated metadata. Raw identity/ordering/zero-versus-unknown semantics
come from the existing reader. This is not another saved-workbook parser.
Consistent empty or unsupported inventories are successful **incomplete**
observations. Invalid JSON, projection, provenance, hashes or cohort assertions
fail without a successful seal and do not fall back to a counterfactual profile.
Any incomplete output directory after a later failure is not accepted evidence.

Only applicable named REGISTERED entries are selected. Unknown/effective/broken
status and excluded groups retain the existing reader/selector semantics.
Reference-list and project-binding completeness remain false; partial metadata
misses never prove absence. Local/project positives, external type queries and
canonical value/call observations remain separate. Unchecked external call
placeholders stay incomplete. Inventory provision is not successful binding.

Saved runs emit **evidence contract 3** and a digest-bound `saved-profile.json`.
The descriptor contains only safe role/IDs, hashes, counts and fixed incomplete
reasons: no raw reference strings, free-form provenance/warnings, license text
or absolute local paths. The manifest/inventory/provenance/selected-inventory
digests and exact source cohort remain traceable; retain the actual inputs in a
separate private bundle. A hash alone cannot reconstruct them. Private Office
workbooks, extracted product metadata and derived catalogs are outside this
profile's scope. A documentation source license is not their publication permit.
`decoded_reference_count` counts the reader's decoded list, not an authoritative
total: unsupported raw groups can withhold that list. Warning presence and the
incomplete reasons remain visible even when its decoded count is zero.

Current aggregation validates contract 3's descriptor, scope, input identities,
row cohort/multiplicity and explicit incompleteness. The pinned historical reader
that predates contract 3 rejects it. Current readers retain support for historical
contract-1/2 artifacts; registered-fixture artifacts require a fixture-aware reader,
and older readers are not guaranteed to preserve newly added fixture scope.
Comparisons reject 1/2-to-3 pairs, altered inventory/provenance/cohort,
selection, profiles or cache identities. The same cohort can be paired across
different runtime/catalog commits only with the existing source/build guards.
Raw and auxiliary result digests remain mandatory; historical 1/2 meanings and
original seals are not rewritten.

For a non-contract-3 run, aggregation also rejects a selected-source project key
or a digest-bound saved-profile `project_id` that matches a disabled
`xlflow-owned-fixture` registration in the source checkout's corpus manifest,
even when all four fixture scope markers are absent. An unsealed extra descriptor
is not identity authority, and historical manifest digests are not required to
match the current manifest; this negative check needs neither Git history nor a
network lookup and does not change ordinary legacy identities.

For legacy evidence containing selected-source or saved-profile identity, keep
these scripts in the source-checkout/archive layout with
`testdata/static-analysis-corpus/manifest.json`; copying the scripts alone does
not supply the required registry.

Occurrence/unique denominators retain unknown and unsupported facts in their
fixed demand/measurement cohort. Failed invocations, unselected scope and the
separate legacy lexical stream do not become resolved semantic observations.
The fixed 200-query lexical stream remains explicitly labeled legacy unscoped
catalog presence. Saved bounded runs keep `gold-results.json=[]`, `gold_sites=0`
and the FP/FN gate **unavailable**, not zero or passed. The existing 24-site gold
ledger and 16-project/378-source provenance do not independently qualify this
profile for diagnostic accuracy, complete corpus inventories or absence proof.
Cold/warm remains resolver reuse, not a performance measurement. Oracle and
1199-procedure performance acceptance remain outside this slice.

### Functional checks

Run the owning Go developer package through `scripts/dev/go.ps1` on Windows,
and ordinary Go on Linux; Python discovery covers strict aggregation and legacy
reader compatibility. These checks use synthetic fixtures, not the full corpus:

```sh
rtk python -m unittest discover -s scripts/dev/catalogmetrics -p 'test_*.py'
```

The acceptance mapping is in [saved-profile-tests.md](saved-profile-tests.md).

## Gold evaluation and remaining acceptance gates

`gold.jsonl` pins 24 real licensed-corpus sites with file digests and exact source
ranges. Project-local declarations and one existing reviewed invalid assignment
provide the initial diagnostic contracts. External-reference, default, With and
UserForm candidates remain explicitly inconclusive until reference/oracle evidence
supports promotion. A spelling in documentation is insufficient binding evidence.
No new VBE observations are claimed; original corpus review contracts are intact.

`--gold` evaluates `no-reference` and `portable-only` on lint, analyze and actual
stdio LSP publications. It uses the corpus host/source adapters but disables
unrelated configurable rules for this **VB029-only** diagnostic profile; the
exact generated config digest is retained per result. Batch binds the entire
project before selecting sites. LSP waits for accepted Full completion telemetry
and a subsequent protocol response barrier, compares a real ranged comment
append in an unsaved overlay with the original, and compares a fresh server.
The corpus source on disk is unchanged. Whole-file exact diagnostic identities
and multiplicity must agree; no result is selected by its expected count.
CLI ranges use one-based UTF-8 byte columns with the corpus missing-end fallback;
LSP uses zero-based UTF-16 positions. FP means VB029 on a gold-valid site; FN is
a missing exact required identity/count on a supported gold-invalid site.
Range/severity/multiplicity mismatches and all inconclusive sites are explicit.

Before calling #1044 complete, run the repository read-only corpus snapshot
workflow twice and compare the catalog target against baseline. The comparator
separates repeatability-only checks at the same SHA from a target comparison.
It attributes catalog-only internal-tree deltas when all non-catalog internal
bytes match; mixed changes require controlled catalog-only/binder-only reruns.
New false positives are an explicit stop gate. Optional private-local generated
profiles are opt-in, must not publish payloads or derived catalogs, and are not
exercised here. No corpus exact-reference inventory has yet been demonstrated;
the reference-profile count remains zero rather than being fabricated.

## Derived correction of earlier evidence

Full-corpus producers write `evidence_contract: 1` seals with the supplied ledger's
`gold_ledger_sha256` (or explicit `no-ledger` identity) and a
`lexical_results_sha256`. The ledger digest covers the exact bytes parsed.
Current artifacts require these fields and both result streams; a missing or
digest-mismatched lexical stream is rejected. Comparisons require equal ledger
identities and equal per-site `expected`, `verdict`, and `config_sha256` before
evaluating changed observations or the new-FP gate.

Historical seals, including the fixed `bdae5411` runs, are intentionally not
rewritten. Their available lexical streams are labeled `historical-unsealed`;
missing historical streams are explicitly `unavailable`, with null groups/counts
rather than zero demand. Historical comparisons validate saved per-site result
inputs but report ledger identity as unavailable. They cannot be paired with a
current ledger-sealed run. Empty gold results yield an unavailable FP gate.
The gate also stays unavailable when every gold verdict is inconclusive;
`valid` or `invalid` rows establish evaluated scope. An observed FP increase
always retains the FAIL gate.

The original `bdae5411` producer incorrectly labeled canonical `external` calls
as `resolved/project`. Preserve those raw files and seals unchanged. Current
aggregation applies `canonical-external-call-is-unverified-v1` before counting
states and bound libraries, and reports `aggregation_classification` with the
original raw digest, derived correction counts, and `producer_rows_modified=false`.
Each group also retains `canonical_bindings` counts so placeholder status remains
auditable. The projection affects only `fact=call / canonical_binding=external`;
confirmed project matches, external value queries, and ambiguous observations
retain their original distinctions.

Running current aggregation over historical raw produces a **derived corrected
summary**, not a new collection or evidence collected by the corrected Go
producer. The raw before/after comparator continues to describe the original
producer rows. Never relabel their collector/compiled revision or source SHA.

The older research workload has 200 queries: **146** three-state symbol queries
(61 Resolved, 85 Incomplete, 0 Absent at `c766ef18`) and **54** compatibility
member-presence checks. It is bounded lexical demand/catalog presence, not
semantic corpus accuracy, authoritative project references, oracle proof or a
performance result. Keep those artifacts separately labeled.
