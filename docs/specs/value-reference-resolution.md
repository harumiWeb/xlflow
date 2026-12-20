# VB029 value-reference resolution

Issue #1022 consumes the reference-scoped metadata capability from #1023.
This is a bounded semantic foundation; the curated portable catalog does not
yet establish the complete unqualified value namespaces needed to reject the
original MSForms typo without additional evidence. Neither issue is closed by
this slice.

An audited private TypeLib value-name superset is an optional source of that
evidence. Catalog revision 5 selects a versioned envelope with positive
declarations separate from conservative name guards. A guard-only read stays
incomplete; only an unguarded miss across all exact applicable references can
be confirmed absent. Partial type coverage does not disable independently
attested value absence. The consumer uses the same tri-state API for both
curated and generated metadata, without interpreting guard data itself.

Current catalog revision 6 binds the revision-5 value-name envelope to a
generation manifest. Explicit tools use `typedb.LoadCapturedSnapshot` once,
convert its caller-owned `InventoryJSON` with the existing adapter, and use its
`Metadata` from that same observation. Missing inventory, invalid paths/digests,
mixed generations and registry-only manifests are rejected before configuration
is applied; they cannot enable absence. See `typedb-publication.md` for the
publication and matching bridge capability contract. This adds no automatic
inventory loading or project configuration syntax. Revision-5 snapshots remain
separate legacy-adapter checkpoints; the revision-6 reader does not inherit their
negative proofs. Metadata changes still require a language-server restart.

Generate the metadata and ordered reference inventory on Windows using the
explicit `type db refresh --reference-workbook` workflow documented in
`portable-metadata.md`. Apply the captured identity, version, LCID, broken
status and order to `[semantic]`; preserve all manifest/output/inventory bytes
and verify hashes when transferring them to Linux. Reading that snapshot needs
no Excel or COM. This does not make initial generation Office-free, establish
redistribution rights, or make the embedded curated catalogs exhaustive.

Procedure IR collects value reads in expressions, arguments, conditions, loop
bounds, return expressions and array indices. Member suffixes, declaration
tokens, named-argument names and control-flow labels are excluded. Syntactic
procedure invocations retain their existing call-validation contracts.
GoSub label operands and optional Next control-variable repetitions are
control-flow metadata; the latter must not duplicate the loop-header finding.
Computed `On selector GoTo/GoSub label1, label2` retains the selector's value
reads but excludes each label operand. `Option Explicit` recognizes token
separators including tabs, multiple spaces and explicit line continuations
accepted by the pinned parser, including LF and CRLF. The value-read and legacy
assignment gates share that recognition. Comments, string contents and separate
uncontinued lines do not enable it; incomplete external evidence still cannot
authorize a negative read. This parser contract does not establish a new VBE
language observation.

The value resolver first applies lexical/project binding, including parameters,
locals, return slots, module constants/enums, implicit Function/Property Get
references, project module qualifiers and predeclared instances. External
lookup follows only after a complete project miss. Project completeness and
the completeness of the reference inventory are independent inputs.
Expression procedure matches do not declare assignment or loop targets: these
checks retain the project resolver's variable lookup. This does not add new
readonly/property-assignment semantics. Source-declared default instances retain
their existing `Set` assignment support and object-module visibility boundaries
remain intact. Workspace-to-project conversion excludes
procedure-owned parameters and locals; their own procedure IR resolves them.

The external resolver distinguishes resolved, absent and incomplete results.
Only an explicit absent result from every applicable namespace becomes the IR
`undeclared` state. A plain project resolver's `unresolved` result cannot create
an expression VB029. The new diagnostic requires `Option Explicit` and a
complete, unrecovered standard-module context. Unknown implicit member binding
in class, document and UserForm modules remains unsupported for new read
errors, while the existing assignment and loop checks continue to operate.
Source-only editor callers must supply a trusted module kind; missing module
context cannot prove a new value-reference failure.
Arbitrary late-bound member suffixes are not diagnosed as undeclared variables.

VB029 remains an always-enabled, nonconfigurable, non-inline-suppressible,
preflight-blocking error. The same legacy target checker and value-reference
projection serve lint, analyze and LSP. LSP no longer emits its separate VB029
receiver warning on a metadata miss.

The optional `[semantic]` reference inventory is documented in
`vitepress/reference/config-file.md`. Entries contain exact name, LIBID,
major/minor version, LCID and broken-reference status. Array order is priority.
TOML decoding requires the presence of both major and minor for every entry;
explicit zero versions remain valid and omitted TOML LCID still defaults to 0.
`references_complete` attests the list only, never a library's namespace
coverage. Without configuration, existing type/member resolution is preserved
and a nonblocking warning states that new expression coverage is incomplete.
With explicit references, only applicable libraries are loaded.

Aggregate reference/namespace completeness controls external value absence, not
the health of every loaded type. The existing WorksheetFunction member and
Application dispatch inspections may use a selected
`Excel.WorksheetFunction` type whose source/confidence are `typelib/generated`,
even when another reference is unavailable or namespace coverage is partial.
Those inspections use this dependency-specific decision alongside the opt-in
default-member inspection described below. Missing,
rejected, curated or incomplete Excel member metadata still fails open; legacy
callers without the scoped resolver retain their artifact-health gate. Batch
analysis and LSP share the same immutable resolver and member metadata, without
changing aggregate completeness or the VB029 negative-proof contract.

Generation publications require valid matching output digests, and a supplied
legacy digest is also validated. Legacy outputs without a digest remain
accepted; the inspection gate checks the selected type's source/confidence,
not digest presence. This does not add a digest requirement to legacy loading.

The opt-in default-member inspection likewise evaluates a resolved generated
receiver's own metadata when scoped namespace coverage is incomplete. A
selected type without a default may retain the existing initialized-receiver
VBA249 classification. Unknown receivers, curated/incomplete metadata and
ambiguous default candidates remain inconclusive under incomplete scoped
coverage. This includes two explicit default flags on the same selected
interface, whether named directly or through an alias. Multiple flags establish
neither absence nor a deterministic dispatch failure. The importer can mark
a write-only property as default, and signatures can accept different argument
counts. Even two readable candidates do not identify the runtime dispatch
target. Known positives and the existing healthy unscoped and complete-catalog
classification are preserved for compatibility. Those paths historically
report VBA249 when they cannot select a unique generated default. This
difference does not authorize external-value absence under partial coverage.

Generated coclass (`kind=class`) member lists do not include an expansion of
their default interface. An empty coclass list cannot establish default-member
absence, even with generated source/confidence. Such absence stays inconclusive;
explicitly exported default positives are preserved. No coclass/default-interface
interpreter or legacy-loading restriction is added.

If the optional TypeLib directory cannot be resolved (for example, neither a
home setting nor an explicit directory is available), batch lint emits a
catalog warning and continues project-local checks. Missing external metadata
cannot authorize an external-name negative, including for a configured inventory.

Sibling/project-ready diagnostic refreshes must admit only the exact current
open document snapshot while serialized with its lifecycle transitions. Closing
or reopening a URI invalidates a captured sibling target even if text and version
are identical. Once admitted, existing generation/cancellation publication guards
continue to prevent stale diagnostics after close/reopen.

LSP pre-launch checks use the same reference scope as server startup. A loaded
project-scoped database need not contain an unreferenced `Excel.Application`;
partial, unavailable or broken optional reference coverage produces warnings
without turning a valid server startup into an environment failure. Database
loading and parser construction remain required. The unscoped runtime path
retains its embedded `Excel.Application` health sentinel. Passing the startup
check does not change reference completeness or enable any new absence proof.

`semanticrefs.ConfigFromInventoryJSON` is a reusable internal adapter for tools
that explicitly apply a captured `reference-inventory.json` to `SemanticConfig`.
It does not add automatic JSON loading to production or new CLI/config syntax.
An omitted inventory schema uses the existing capture shape; explicit schema 1
is supported and other schemas are rejected. Invalid JSON is an error. Null or
missing LCID/version, invalid identity and unavailable sources are excluded with
reasoned warnings, preserving the relative priority of retained entries. LCID 0
is an exact locale only when explicitly present. Exclusions, empty usable lists,
broken references and an incomplete input list keep `references_complete=false`;
healthy complete lists preserve `true`. A known broken identity can be retained
with `broken=true`, but cannot enable absence. The authored GUID validation is
unchanged. Consumers must surface conversion warnings and explicitly write/apply
the resulting TOML; manually omitting unknown entries must likewise keep the
list incomplete, rather than turning unknown LCID into zero.

Captured major zero is excluded with a warning and forces
`references_complete=false`, matching the validated snapshot's stricter identity
policy. This applies to both the legacy capture shape (schema omitted) and
schema 1. Earlier byte-only conversion retained captured zero; it no longer
turns that unverified capture into an authoritative project configuration.
Explicitly authored TOML/project major zero remains supported, as do captured
minor zero and an explicitly present LCID zero. The adapter signature, snapshot
validation and authored-reference matching contract are unchanged.

Metadata is immutable within a language-server session. Reload the server
after editing project references or metadata files. Resolver cache identities
include inventory order, version/locale, coverage and content; diagnostic
caches include that identity. Source overlays use the current workspace
snapshot, so unsaved sibling declaration changes invalidate their dependent
diagnostics. Reference resolution performs no I/O or project scan per token.
The procedure diagnostic cache does not include sibling project-binding identity.
With reference-aware analysis, Fast therefore withholds cached VB029 from
unchanged procedures rather than replaying an obsolete project-dependent error;
changed procedures are still analyzed and Full replaces the preview. Withholding
must leave the cached snapshot immutable. This addresses an observed request-API
cache defect; it does not establish a historical editor scheduling failure.
With explicit reference resolution, an unsaved sibling declaration change
also republishes impacted open documents without editing those callers. This
always-enabled VB029 refresh is independent of the VBA237 setting.
Observing a complete project revision does not acknowledge diagnostic delivery.
Impacted paths remain queued until handed to the dependent scheduler; incomplete
or canceled observations cannot consume them. Acknowledgment is bounded by the
observed revision, so an older handoff cannot remove a newer impact on the same
path. Open/edit/close/watcher baseline observations and project-ready retries
share this boundary. Admission still requires the exact current open snapshot;
closed or replaced instances are not reopened by a retained batch.
At admission a dependent refresh preserves the receiving document's live
notification context, including when queued behind an overlay. Closing or
reopening the document that requested a project-ready retry cannot redirect
or suppress publication for an unchanged dependent.
Source-only open documents propagate their cached parse-recovery state into
project completeness. A symbol-only snapshot callback cannot attest that
completeness; new negative reads wait for the canonical complete resolver used
by project-aware Full diagnostics. A plain external resolver miss remains
incomplete; only its explicit `undeclared` result can produce VB029.
VB029 CLI lint/analyze columns are one-based UTF-8 byte columns. Editor
diagnostics use UTF-16 offsets; the analyze-to-editor adapter converts VB029
byte ranges exactly once, including Unicode prefixes and multiline reads.

Tests use clearly synthetic exhaustive namespaces to exercise confirmed
negative results. They do not establish that the real Office exporter or
curated baseline is exhaustive. Actual local VBE observations separately
confirm the undefined expression/MSForms typo rejection and neighboring valid
references. Rejected fixtures remain explicitly unbound until the fixture
analysis has suitable complete metadata; this acceptance gap remains tracked
by #1022/#1023.

Builtin constant-assignment tests use an explicit builtin-only snapshot for
both declarations and constant values, independent of ambient generated catalogs.
The missing-project-config LSP check uses a dedicated current synthetic TypeDB
fixture so prerequisite checking cannot bootstrap or read/write a shared runtime.
Collision and shared-directory nonmutation controls protect this test boundary;
they do not establish the cause of a historical hosted-runner failure.

Private exact-reference verification may connect those same sources to the
shared diagnostic on lint, analyze and production stdio LSP, with the accepted
neighbors forbidding VB029. Such evidence is conditional on the captured
reference/metadata profile. It does not change the committed Excel-free
fixture's unbound status: that fixture deliberately has no external inventory
or private catalog. Do not promote a default binding using a synthetic
exhaustive namespace or publish generated Office data to satisfy the fixture.

The reference-edit benchmark waits for the target revision's Full publication.
It captures the Full revision when each notification is enqueued because protocol
notifications may omit Version. A later global revision must not relabel a queued
Fast event. Earlier edit timings using a later global read are historical samples
and do not prove the stated Full-publication latency; independent load/index and
ready-hover measurements do not use that waiter. Corrected synthetic edit samples
are separate observations, not a statistical no-regression comparison or an
actual-Office-catalog performance guarantee.
