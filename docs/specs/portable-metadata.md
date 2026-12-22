# Portable reference metadata

Issue #1023 supplies portable positive symbol knowledge and an explicit absence
contract for Issue #1022. Analysis loads pure-Go embedded JSON, with no runtime
Excel, COM, network, registration, paid service or account dependency.

## Lint constant metadata selection

Batch constant folding and standalone array-shape/constant-write checks use the
same existing reference metadata adapter as lint declaration visibility. An
authored complete empty inventory, unsupported library profile, broken reference,
or mismatched version/LCID must not gain external constants from the historical
unscoped runtime loader through a separate caller path. Qualified expressions
and project constants derived from them follow the same boundary as bare names.

Historical unscoped use and matching explicit local metadata retain their
existing positive behavior. Missing, malformed or nil external metadata does
not prove a constant value or a constant-write target; local source constants
and literal-invalid-bound diagnostics remain available. This selection does not
change binder/schema/profile eligibility, public loader contracts or rule
severity, and does not make partial metadata complete. Duplicate bare constants
remain conservative for folding while the existing resolver preserves reference
order and qualified declarations.

## Explicit portable-only LSP startup

`lsp --portable-only` selects embedded metadata for both `--check` and `--stdio`
before bootstrap. It never resolves or reads generated cache files, including
current compatible caches, and never invokes TypeLib acquisition, registry or
Windows probes, a native bridge, WSL delegation or network acquisition. WSL
opt-in conflicts fail before probes; `--wsl=false` is an explicit local override.
Normal startup retains best-effort migration and applicable generated precedence;
explicit `type db init/refresh` retain their existing trust/publication contract.

With a project inventory, the embedded loader reuses exact identity, reference
order and partial namespace rules below. Without one it preserves compatibility
embedded positives but cannot prove absence. Missing, broken, inapplicable or
partial metadata remains incomplete, with nonblocking warnings. Check output
identifies `embedded-only` and omits generated-cache status rather than suggesting
that ignored local metadata was used.

The VS Code default-false `xlflow.lsp.portableOnly` sends this selection to both
launch and Check Environment. Unknown flags fail closed without an unprotected
retry. Automatic update checks are suppressed while selected; manual updates
remain explicit. The update service has no cancellation API for a process
already started before selection, so selection is not an in-flight network kill;
its automatic result prompt is suppressed. These are startup/metadata contracts,
not a whole-editor sandbox or a VBE/native execution guarantee.

The client manager invalidates pending lifecycle generations synchronously on
stop/restart, and permanently on dispose, before availability refresh awaits.
Start/stop/restart share one queue. Invalidation releases obsolete childless
workspace/configuration discovery from that queue; the underlying I/O is not
aborted and late results/rejections are consumed without launching. A selected
workspace change can also restart pending discovery. Once a client exists,
start/trace/retirement must settle before a queued stop can proceed; no timeout
bypass, forced process kill or retroactive cancellation of a launch already
handed to the library is promised. A retiring
client remains owned until child absence is confirmed. A rejected stop without
observed exit blocks replacement, preserves the caller's error and provides a
window-reload hint; library stop
success does not establish OS-level complete termination. Selected CLI identity
changes also invalidate old update status, without enabling automatic requests
under portable-only or reusing an old CLI's pending manual result.

The child-ownership adapter is coupled to exact `vscode-languageclient` 10.0.0.
It retains the existing Executable transport through a protected thin wrapper
and the public `serverProcess` getter, capturing a child before connection setup
can lose that reference. `exit`/`close` and already-set exit/signal codes release
that reference. Normal stop waits for exit; after rejected stop, logical Stopped
success alone cannot release ownership. Only this version's no-PID Executable
stdio primitive-string failure matching the specified command permits failed
spawn recovery, with a real child taking precedence. Error objects, unrelated
strings, StartFailed or an empty getter alone do not prove absence of a child.
Unknown cases remain fail-closed with a reload hint. No private dependency API,
custom spawn factory or kill/timeout overtaking is introduced in production.
The existing non-detached delayed cleanup stays in the dependency. Pin/source
contract tests require a new audit before upgrading; pinning does not bump the
resolved version. A missing exit notification can leave normal shutdown queued,
and early library restarts may be refused until manual retry. Extension-host
termination/reload and descendant-process cleanup remain unproven.

Availability publishes and returns only the stable configured-path generation;
same-generation probes are shared. Update checks prefer the current availability
source, refresh stale manual snapshots, and revalidate configured path and known
version selection before executing or publishing. An in-flight old result is
discarded without starting another automatic update while portable-only is set.
For automatic requests, both successful and failed results arriving while that
policy is selected are discarded before status, prompt or lastChecked updates.
An explicit manual request remains available and does not borrow an automatic
request whose result must be discarded; already-started traffic is not cancelled.
If a manual caller already shared automatic work before opt-in, a discarded
result triggers one fresh explicit manual check only while the captured CLI
selection/generation is still current. Same-selection callers share that manual
check, and a changed selection is never retried. Discard clears and notifies the
request's own checking state, including pre-spawn invalidation, without clearing
a newer manual request's checking or completed result.
Within the same CLI selection, a newer request retains ownership of its pending
or completed status. Turning portable-only off does not restore an older
automatic producer's right to replace a newer manual result or prompt, for either
success or failure. Manual callers that share work keep the latest explicit
intent authoritative, so an older joined caller cannot start another recovery
after a newer manual request completed. Ordinary same-selection sharing remains;
this does not cancel already-started traffic or install an update.
Configured-path events invalidate both selections synchronously before awaiting
the next availability probe. Update requests also retain that selection's
generation, so A-to-B-to-A cannot reuse or publish an old A result even when the
path/version strings match again. This discards stale results; it does not
forcibly cancel traffic that has already started.

Check Environment captures a configured-path/policy generation at request time.
After CLI detection and managed-command preflight, the runner validates that
generation and both values using the same configuration object used for spawn,
without an intervening await. A superseded check that reaches this guard returns
failure with a rerun hint, releases managed ownership, and retains the same guard
on a busy retry. Earlier availability or coordination refusal retains its
existing error and never receives a portable-startup failure warning. Such a
warning requires the check's child spawn observation and a failed exit, and
revalidates the captured selection immediately before publishing it.
No protected flag is removed as an older-server fallback. Events invalidate ABA
selections; value comparison also catches unnotified differences, but cannot
detect an entirely unnotified change away and back. Checks already started are
not retroactively cancelled by this launch guard.

## Loading and compatibility

Applicable generated values are indexed before retained portable values,
including portable global-type members. Generated constants win bare and
library-qualified spellings within the same reference even when enum groups differ.
Enum-qualified entries remain distinct, and an earlier project reference still
wins over every later reference. Candidate inventory sorting is unchanged.
All canonical type-name passes precede explicit aliases. Within the alias pass,
generated aliases precede retained portable aliases; an alias cannot displace a
canonical declaration, and earlier-reference priority remains unchanged.
The preferred alias names come from the generated source DB, not its merged
record: inherited portable aliases enter only the later fallback pass. Alias
resolution still returns the applicable canonical declaration. For outputs that
keep the portable overlay, it retains readable portable members omitted by
partial generated metadata. Ordinary namespace-covered outputs instead stand
alone as described below; type-name coverage does not prove complete members.
When both declarations explicitly generate the same alias, the existing
deterministic type order is unchanged; this does not create a new
ambiguity-resolution policy.

Unreadable module-variable/constant type entries are contained individually.
Readable declarations remain exported, while the recorded audit failure disables
the library's values-coverage proof. Restricted parents/names remain guards and
never become positive declarations as a consequence of this recovery.
Member descriptor/return/parameter failures are contained per member as well;
readable hidden and visible members remain exported and the failure disables
values coverage. The affected type's `confidence` becomes `incomplete`, so an
artifact-healthy registry-only cache cannot authorize member/default-member
absence from that partial type. Readable members and default-member positives
are retained. Other healthy types keep `generated` confidence even when the
library audit is already incomplete; library-wide coverage is a separate proof.
Native [TLIBATTR](https://learn.microsoft.com/en-us/windows/win32/api/oaidl/ns-oaidl-tlibattr)
version words are zero-extended from the managed signed fields at every identity
boundary, including audit strings. Registry locale selection considers only the
current host platform, without changing a captured reference's exact locale.

`typedb.LoadForProject(dir, ReferenceInventory)` returns a library-scoped `DB`
and an immutable `Symbols` index. Reference order is project reference priority;
the first applicable reference providing a name wins across types and values
for `SymbolAny`; kind-specific lookup keeps its own namespace. Within a single
reference, `SymbolAny` retains value-first selection.
Namespace qualifiers are considered only when no type/value declaration matches;
they cannot hide a declaration from a later reference. Bare type names carry a
library-qualified index entry as well as their unqualified spelling.
The caller must resolve project declarations and local shadowing first. This API handles external names,
not project declaration visibility, conditional compilation, UserForm controls,
document-module members, `Me`, or arbitrary late-bound member expressions.

Each `Reference` supplies `Name`, `LibID`, `Major`, `Minor`, optional `LCID`
(default 0) and optional `Broken`.
Matching is case-insensitive, accepts GUIDs with or without braces, and requires
valid GUIDs on both sides, nonblank names, nonnegative major/minor/LCID and the
exact library identity/version/LCID. Broken references and unknown versions are
unavailable, even when their names match familiar libraries. An explicit project
reference with major zero can match an exact major-zero manifest; missing
versions must remain incomplete at the input
adapter. This does not change the stricter captured-snapshot identity validation.
Name prefixes never imply library membership. The manifest describes collected metadata, **not** a
project's references. Consumers must obtain references from an authoritative
project/workbook inventory; absent that, pass `Complete: false`. Do not invent
references from source spelling, installed libraries, or the portable baseline.
Production consumers use the configured `[semantic] references_complete` and
ordered `[[semantic.references]]` identities through `semanticrefs.Inventory`.
Normal loading selects applicable generated and embedded metadata through
`LoadForProject`; portable-only LSP loading selects applicable embedded metadata
through `LoadEmbeddedForProject`, without consulting generated caches. The legacy
compatibility loader applies only when no reference inventory was authored.
Without an authoritative inventory, keep `Complete: false`. Setting
`references_complete = true` certifies the list only and never turns a partial
catalog into exhaustive namespace metadata.
The VBA standard library is implicit in VBA, but its version still needs an
identity in this inventory. `PortableReferences()` describes supported metadata;
it is not a default project reference inventory.

The initial bounded selection is VBA 4.2 (`000204EF-0000-0000-C000-000000000046`),
Excel 1.9 (`00020813-0000-0000-C000-000000000046`), Office 2.8
(`2DF8D04C-5BFA-101B-BDE5-00AA0044DE52`), and MSForms 2.0
(`0D452EE1-E08F-101A-852E-02608C4D0BB4`). These identities were recorded in the
repository's `forms-reference-excel/form-free.json` and `two-forms.json` fixtures.
They bound fallback selection; they do not establish compatibility with every
installed Office product, locale, architecture or host build.

Embedded curated metadata covers selected types, members/signatures, enum types
and values, constants, global functions and properties. Examples include
`Excel.Worksheet`, `Excel.Range`, `MSForms.ComboBox`, `Office.FileDialog`, `xlUp`,
`vbCrLf`, `fmShowDropButtonWhenAlways`, `msoTrue`, `Abs`, `Debug`, `Err` and
`Application`. `VBA.Global` explicitly marks `global_namespace: true`; other
modules' members are not assumed globally accessible. Existing unscoped APIs
remain available for compatibility.

Reference names are trimmed consistently before metadata selection, extraction
and indexing. Each selected manifest output owns its `global_values`
declarations: their return types may be primitive, external, or unavailable and
do not determine the declaring library. `vbadb.LibraryOutput` preserves those
declarations while filtering types/constants by their declared library; it must
only be used for a manifest output whose globals belong to that library, not a
mixed-library aggregate without declaration ownership. Merely returning another
library's type does not enable that library as a project reference.

An exact applicable generated output takes priority over portable entries for
that library. Missing/malformed/stale manifests and missing outputs retain
applicable portable positives and produce truthful incomplete-resolution
warnings. Incompatible versions and unreferenced local files are ignored.
`LoadForRuntime` retains its historical unscoped overlay contract; its existing
`Complete` field describes artifact health and is **not** namespace coverage.
For manifests carrying `reference_inventory`, flat runtime loading always sets
`Complete=false`: even a complete captured inventory proves only its own project,
not the ordinary analysis/LSP caller's references. Digest-valid positives still
load. Use the verified snapshot/project reader with matching context to retain
its namespace coverage and scoped negative results. Registry manifests without
an inventory binding retain their existing artifact-health behavior; leftover
inventory files are not adopted as project context.
`LoadForProject.Complete` instead requires explicit type and value coverage on
all listed references and a complete inventory.

## Positive resolution and absence proofs

`Symbols.Resolve(name, SymbolAny|SymbolType|SymbolValue)` returns `Resolved`,
`Absent` or `Incomplete`, with the known type, constant or global signature.
Qualified library names and qualified enum constants are supported, but a
namespace qualifier is not itself a type declaration. The resolver builds indexes
once; lookups do not scan catalogs. Returned declarations are caller-owned deep
copies, including nested member/parameter slices. Mutating them or the returned
compatibility `DB` cannot change the resolver's metadata. Copy cost is
proportional to the returned declaration. `CacheKey()` hashes the reference inventory,
selected metadata and coverage content. It includes reference priority and
completeness, independent of cache directory paths or modification times.

Constant enumeration computes each candidate's folded library/enum/name
identity once per call, then uses it for stable sorting and deduplication.
Raw library, enum group, name, kind, type, value and summary remain the ordered
tie breaks. Keys are local to enumeration; there is no mutable DB-wide/global
cache. This reduces repeated normalization without changing winners, caller
ownership, tri-state results or resolver cache identity.

Positive resolution establishes that a known applicable external declaration
exists. Partial higher-priority libraries can still conceal conflicting names;
the returned known candidate must not establish exhaustive overload selection or
VBE compilation success. Consumer binding must preserve uncertainty where such
conflicts affect diagnostics or type inference.

Every shipped curated catalog is **partial**. Neither a successful load nor a
failed lookup is evidence that a name is undeclared. In particular, the valid
`fmShowDropButtonWhenAlways` is portable positive knowledge, while the unqualified
typo `fmShowDropButtonAlways` remains `Incomplete` when using only this baseline.
The same applies to `UndefinedConstXYZ` and `AlsoUndefined`. There is no prefix
heuristic, arbitrary typo allowlist or claim that this partial implementation
finishes the original Linux reproduction acceptance criterion.

A generated manifest may opt into `namespace_coverage` per library:

```json
{
  "types": true,
  "values": true,
  "evidence": "producer-specific audited extraction contract and source identity",
  "sha256": "SHA256 of the exact generated output bytes"
}
```

This is a trusted producer assertion, not an automated proof: the producer must
audit the complete namespace of that exact library/version. `types` means all
accessible type names; `values` means every accessible global constant,
function and property, including global modules, inherited/app-object globals,
aliases and relevant visibility. The digest binds the assertion to bytes;
neither the digest nor nonempty evidence independently certifies the assertion.
Pre-revision-5 importers do not emit this assertion. Missing evidence leaves coverage
partial. An explicitly supplied digest that does not match the output rejects
that generated output entirely, including positive declarations. When an assertion covers either namespace, the local
output stands alone rather than silently mixing portable additions into its
asserted name set. The revision-5 superset contract below is different: it
protects possible names independently of positive declarations, so compatible
curated positives can remain without weakening its negative proof.

### Local value-name superset contract (introduced in catalog revision 5)

`typelib-value-name-superset-v1` covers **value misses outside a conservative
name superset**, not exhaustive positive declarations. Outputs use a version-2
envelope: `{"schema_version":2,"symbols":{"types":[],"constants":[],
"global_values":{},"value_name_guards":[{"name":"PossibleName","library":"Library"}]},
"audit":{...}}`. `namespace_coverage.contract` must be recognized, the envelope
must be version 2 with guards, and evidence/digest must match before coverage is
accepted. Unknown envelopes/contracts fail open. The flat schema remains valid
for curated and legacy positive metadata. Manifest schema stays 1; catalog
revision 5 introduced this envelope. Current publication uses catalog revision 6
and the [generation publication contract](typedb-publication.md). A pre-PR reader warns on revision 5 and marks the result
incomplete. It can open and parse the output JSON, but its flat-schema decoder
does not recover declarations nested in the version-2 envelope; generated
positives are lost and built-in fallback remains. Without a manifest it also
enumerates generation files. That binary's protection comes from the envelope,
not filename exclusion. Preserve a separate revision-4 generation for rollback,
or restore/regenerate one using a matching older CLI and bridge. A legacy revision-5
in-place refresh removes the previous generated files before import; revision 6
retains them until its manifest commit point. Changing a revision number does
not convert the envelope back to the older declaration format.
The updated loader separately excludes unpublished generations and applies
scoped revision checks. Never rewrite the revision to bypass
compatibility checks.

Workbook capture uses the distinct bridge operation `type-db-reference-capture-v2`.
Older bridges reject that unsupported command before reaching registry import;
the caller never retries capture as a legacy import. A successful capture must
return `type_db.reference_capture: "supervised-v2"`, matching generation/publication
fields and the inventory path/digest. Registry import uses `type-db-import-v2`;
the new bridge retains the old registry-only operation for older callers, with
revision-6 output that older readers treat conservatively.
This capability boundary is independent of catalog revision and preserves the
existing metadata schema and reader API.

Every declared type name, FUNCDESC name and VARDESC name is collected, including
hidden/restricted entries. Raw names and the exporter's leading-underscore
canonical spelling are protected. The audit recursively walks all roots of
each containing TypeLib reached through impl/default/dual interfaces, alias,
return, parameter and variable descriptors (including pointer and array
elements). It also visits referenced type information not separately listed as
a root. Identity/type deduplication terminates cycles; failed edges retain
failure evidence and prevent coverage. This intentionally includes instance
members and unavailable globals: a guard hit is `Incomplete`, never `Resolved`
or `Absent`. Existing positive declarations win before guards are consulted.
This may suppress valid diagnostics; it cannot establish compile success.

The bounded audited identities are VBA 4.2 LCID 9, Excel 1.9 LCID 0, Office 2.8
LCID 0, MSForms 2.0 LCID 0, stdole 2.0 LCID 0, plus VBIDE 5.3 LCID 0 as reachable
closure. VBA/Office identities are listed above; stdole is
`00020430-0000-0000-C000-000000000046` and VBIDE is
`0002E157-0000-0000-C000-000000000046`. The closure does not enable additional
project references or export its members as globals. Every reference must be
listed in actual project priority order. Other versions/locales/libraries,
broken or unavailable sources, unsupported descriptors and any failed traversal
disable that reference's coverage, and therefore unqualified absence proofs.
Type coverage stays false. The bounded support table does not certify every
Office build: successful traversal of the actual source and all its closure
is still required. `source_path` is only a locator: source hashes and file
versions are omitted because reading a path after COM loading cannot bind those
bytes to the loaded TypeLib. The output digest identifies the generated JSON.

Hidden is browser visibility, whereas restricted is macro accessibility; see
[TYPEFLAGS](https://learn.microsoft.com/en-us/windows/win32/api/oaidl/ne-oaidl-typeflags)
and [hidden](https://learn.microsoft.com/en-us/windows/win32/midl/hidden).
App-object publication includes a global instance and interface members; see
[appobject](https://learn.microsoft.com/en-us/windows/win32/midl/appobject).
The guard audit deliberately avoids relying on a precise visibility filter.
Positive export includes module VAR_CONSTs, module variables/functions and
properties, and app-object/predeclared instance names; restricted members are
excluded from positive exports. Unexported inherited/app-object declarations
remain guarded rather than being guessed as positives. Imported type visibility
and alias semantics do not receive exhaustive type coverage.

`LoadForProject` compares the manifest bytes before and after reading all selected
outputs. If the manifest changes or becomes unreadable, it discards every
generated declaration from that attempt and returns portable fallback with an
incomplete-resolution warning. Stable legacy outputs without digests remain
usable for positives. This check alone cannot detect an already mixed snapshot
left by competing writers, so the Windows producer also serializes publication.

The TypeLib importer first acquires the common `type_db_directory` destination
lease, then a cross-process named mutex for the entire synchronous
import/output/manifest operation. The named mutex key uses the full output path with
trailing separators removed and Windows case folded. Acquisition and release
must stay on the same thread; cancellation while waiting does not touch files,
and an abandoned named owner is recovered only after common acquisition. Common
crash markers remain quarantined for explicit offline recovery.
Different canonical directories are independent. Windows resolves the nearest
existing ancestor before deriving the common identity and passes that canonical
path to the named lease; a junction and its target can therefore share a lease.
Missing descendants retain that resolved ancestor, while other resolution errors
are rejected. This is canonical path identity;
physical junction/symlink alias unification is not claimed.

Every published output has a fresh `.<32-hex-generation>.generated.json` suffix,
and `manifest.Output` names that exact generation. Capture inventory is immutable
`reference-inventory.<generation>.json`, named and hashed by the manifest.
Outputs/inventory/temp manifest are staged without removing the old publication;
a same-volume manifest rename is the single commit point. Only after commit are
old generated outputs, legacy/current orphan inventory names and temporary
manifests cleaned. Cleanup failures warn without reporting publication failure.
The `*.generated.json` suffix is reserved for publisher-owned outputs, including
legacy stable names. Publication/refresh cleanup removes manual files using that
suffix too. Manual JSON intended to survive refresh must use a nonreserved name;
only unrelated files outside the reserved output/inventory/temp patterns are
preserved. Registry manifests have no inventory field and
cannot adopt a leftover capture inventory. See the publication contract for the
validated `LoadCapturedSnapshot` API and coordinated, generation-bound clean.
An old reader can receive missing metadata if its old generation is cleaned,
but cannot read a newer version through the same filename. Both scoped and
legacy manifest-driven reads retain missing-to-incomplete behavior. Without a
manifest, legacy loading skips generation-shaped outputs as unpublished while
preserving historical manually supplied stable-file positives. No manifest-free
fallback may silently select an unverified generation.

Legacy runtime loading uses one manifest observation for both output selection
and artifact completeness. If the observation is missing, that load retains
manual-file positives but stays incomplete with the missing-manifest warning,
even if a publisher creates the manifest before loading finishes. A subsequent
load can consume the newly published generation.
Both manifest-driven readers verify supplied output digests against the same
bytes passed to their decoder. Legacy outputs without digests remain usable for
positives. Runtime loading does not perform the project reader's second manifest
observation. Manifest-free runtime fallback excludes legacy `reference-inventory.json`
and `reference-inventory.<32-hex-generation>.json` case-insensitively,
as well as unpublished generation outputs; manual JSON declarations remain usable.
Other inventory-like names, including `REFERENCE-INVENTORY.custom.json`, remain
eligible manual declarations; a prefix alone does not establish publisher ownership.

These guarantees apply to the cooperating producer protocol. A third-party or
older producer that bypasses it, overwrites stable names, and supplies no digest
still needs a publication/generation agreement; successful loading is not proof
of compatibility or namespace completeness. The single-manifest commit provides
atomic visibility, not power-loss durability or retention of every old generation.

An unqualified miss becomes `Absent` only when inventory completeness and all
applicable namespaces for that symbol kind are explicitly covered. A one-level
`Library.Name` miss needs complete inventory and that library's corresponding
coverage. Unknown/unreferenced namespaces, arbitrary member qualification,
partial outputs, broken/third-party unavailable references and unsupported
contexts remain `Incomplete`. Even external `Absent` is insufficient for VB029
unless the consumer has independently established complete project and
conditional binding. A complete empty inventory does not imply a complete VBA
environment.

## Provenance and distribution

`internal/vbadb/builtin/catalog-provenance.json` is embedded alongside the symbol
JSON and records sources, revisions, license links, attribution, modifications,
coverage and version-selection evidence. The pre-existing curated VBA, Excel,
MSForms and common COM entries remain project-authored data at xlflow baseline
`e01d6733cd94e39ef1fb433248d61a0525c93995`; this change does not retroactively
claim an independently audited upstream origin for every old entry.

New MSForms ShowDropButtonWhen constants, Office MsoTriState constants and the
small FileDialog surface are transcribed from Microsoft Corporation and
contributors' [Office VBA reference](https://github.com/MicrosoftDocs/VBA-Docs)
at revision `cfee1b35b419270636defdbee0ac96e5ded071bb`. That repository's
[LICENSE](https://github.com/MicrosoftDocs/VBA-Docs/blob/cfee1b35b419270636defdbee0ac96e5ded071bb/LICENSE)
is [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). This transformation
selects identifiers, numeric values and signatures and omits explanatory prose
and code samples. Attribution, modification notice and warranty/license links
are retained in the embedded provenance resource. No Microsoft endorsement is
implied. The source license is evidence for these documentation-derived entries;
it does **not** establish redistribution rights for arbitrary Office product
DLLs, TypeLib binaries, interop assemblies or full product-extracted catalogs.
None of those payloads are added by this change.

## Generation and update procedure

### Reproducible Tier 1 documentation slice

Issue #1043 adds `scripts/portable-catalog/generate.py` and a checked-in, licensed
source bundle pinned to VBA-Docs revision
`98410e36dbec545ad507cbca370a13c1b948b881`. Its lock binds the original source
bytes, bounded selected excerpts, source ownership and reviewed projections.
`generate` and `check` operate offline; only the explicit `fetch` operation
downloads the pinned public documentation. Runtime commands and ordinary Go tests
continue to consume embedded JSON without Python, Office, COM or network access.

The generated `zz-portable-tier1.json` extends the existing partial-positive
baseline. `portable-tier1-provenance.json` binds its exact bytes, attribution,
lock and input digests, selected profiles, facts and omissions. Existing
`catalog-provenance.json` remains the provenance of earlier curated entries.
Documentation-derived types remain `xlflow/curated`, never `typelib/generated`;
mechanical generation establishes neither member completeness nor namespace
coverage. No absence guard or project reference inventory is synthesized.

The slice covers documented VBA constants and selected intrinsics, 18
corpus-demand Excel enum groups, MSForms ShowDropButtonWhen/ScrollBars settings,
and reviewed Range/TextBox/ComboBox signatures. VBA constant-table titles do not
create invented enum declarations. `Range.Value` exposes its optional data-type
argument. Conflicting Workbooks.Open FileName documentation retains the legacy
signature pending independent language evidence; platform-dependent `vbNewLine`
and null-BSTR semantics are not converted to unconditional literals.

Validation checks the entire bundle and fact set before either output is
replaced. Individual file replacements are atomic; this developer operation is
not the generated-TypeLib runtime publication protocol. Commit both reviewed
outputs together. Missing/changed sources, missing license evidence, unsupported
syntax, ownership and value/signature conflicts fail without modifying previous
outputs. Receiver inputs must agree on type kind (default `class`) and global
namespace status (default false). Member categories are restricted to methods
and properties; equal signatures differing only in member-name case keep the
first spelling/category, while conflicts across either category fail. Provenance
binds the exact lock bytes parsed for the projection, without a later lock-file
read for hashing. The documented Windows/Linux reproducibility check compares exact bytes
from two offline runs. See
[the generator guide](../../scripts/portable-catalog/README.md) for source
selection, licenses, commands, tests and known limitations. This slice does not
complete #1023's unqualified typo-negative acceptance.

Issue #1058 extends this pipeline with explicit reviewed type facts and 90 Forms
initialization members. Ten standard control types, ComboBox/ListBox Value
defaults, and the Controls collection/element hint reuse schema-v1 fields.
The `reference-v1` source selection retains object/property remarks but excludes
examples and rejects fenced code/comments. Type facts require source evidence
as a nonempty list of nonempty, non-whitespace strings, each present in the
pinned selected text; scalar strings and malformed elements are rejected before
either existing output is replaced. The normal source selection stays unchanged;
unknown metadata keys, conflicting hints and malformed default/collection
combinations fail before output replacement. No inheritance or COM identity is
inferred. Unspecified scalar types stay Variant, and ambiguous List arity,
dynamic-receiver members and event wrapper types remain incomplete. This is
catalog knowledge, independent of #1048 FormSpec persistence and #1046 inventory.

The generator records an observed source-file hash at module initialization and
uses that snapshot for `generator_sha256`. It checks for on-disk drift at the
start and end of generation; detected changes or unreadable source stop before
output replacement. Python has already loaded the code before this snapshot:
the hash does not authenticate loader input or cover pre-snapshot replacement,
loader/cache differences, or changes after the final check. Use a stable checkout
and offline regeneration check; this guard is not a self-authentication or
multi-file publication protocol.

### Earlier curated and local TypeLib updates

The earlier curated files use schema-v1 JSON, not an unrecorded COM snapshot.
To update those files manually, pin an authoritative documentation source revision,
verify its license and preserve notices, transcribe only the intended entries,
record source paths and transformations in the provenance resource, then run
`scripts/dev/go.ps1 test ./internal/typedb ./internal/vbadb`. Review both positive
entries and missing-name tests. Bump the portable provenance revision when its
data changes; change the version selection only with identity evidence and
version-specific tests. Never mark the full curated library complete merely
because an individual enum table lists all its values.

Local generation remains `xlflow type db init` / `xlflow type db refresh`
through the existing Windows bridge (`--library all` selects all supported
available targets; `--dir` selects the output directory). It is an explicit
developer operation, not an analysis dependency. Schedule any live Excel/VBE
collection sequentially with other oracle work.

`xlflow type db refresh --reference-workbook C:\private\Project.xlsm --dir C:\private\typedb`
requires an explicit destination (registry generation retains its existing
default). Before starting COM it accepts only inspected, unencrypted xlsx/xlsm
packages. The 10,000-entry central-directory budget is checked with bounded
storage before ZIP entries are materialized; ZIP64 and split archives are
unsupported. Every `.rels` part receives relationship validation even when its
declared content type is an otherwise opaque image or VBA project.
The required `xl/workbook.xml` part also receives full XML body inspection
regardless of an opaque declared content type; a valid workbook root alone does
not permit defined names or other rejected active content to escape inspection.
Worksheet relationship targets cannot use PNG, JPEG or VBA-project content
types to escape XML body inspection. Ordinary image/VBA binary parts retain
their opaque handling; this policy does not assert how Excel interprets a
malformed package.
Legacy/binary/template formats, encrypted containers, XLM macro sheets,
defined names, formulas, external relationships/connections and unsupported
active parts are rejected with a reason. This bounded capture contract does not
change supported formats for ordinary analysis or registry import.

The input is copied under a privately owned temporary path, inspected there and
kept locked against writes/deletion until Excel closes. The inspected hash and
the path opened by Excel describe the same bytes, independent of later changes
to the caller's original path. Parsing prohibits external XML/DTD resolution and
bounds part counts/sizes. Copying can change relative project-reference resolution;
such unavailable sources cannot establish coverage.

Capture opens a dedicated Excel instance with VBA automation macros disabled,
explicit empty open/write passwords, no link updates/notifications, read-only
opening and no read-only-recommendation prompt. Excel's AutomationSecurity does
not disable XLM; preflight rejection supplies that input boundary, not
DisplayAlerts or read-only mode. See [AutomationSecurity](https://learn.microsoft.com/en-us/office/vba/api/excel.application.automationsecurity)
and [Workbooks.Open](https://learn.microsoft.com/en-us/office/vba/api/excel.workbooks.open).
The inspected copy is passed to a dedicated supervised capture process. After
validation, the supervising bridge starts the registered Excel executable with
`/x /automation`, hidden and without shell execution. It verifies the absolute
registered EXCEL.EXE path and original filename/product metadata; the installed
registration remains a trusted input, not a new certificate/trust policy.
The parent retains Process.Start's kernel handle **before the worker exists**.
This avoids unknown ownership if a worker stops before notification or ACK.
Startup-file suppression follows [Microsoft's automation-switch guidance](https://learn.microsoft.com/en-gb/troubleshoot/microsoft-365-apps/excel/files-open-automatically).

Before COM attachment, settings changes, Open or Quit, the worker validates live
OS process identities and actual ancestry: its supervisor must have the same
apphost image, be older than the owned Excel, and be the actual parent of both
Excel and the worker. The claimed owner must match the live PID, creation time
and image. Missing ancestry, parent exit, PID reuse, image mismatch or unrelated
ownership fails closed. Nonce/ACK is protocol agreement, not authority. The
worker independently validates and read-locks the same parent-owned copy before
opening it; it creates no additional untracked copy. These checks are a local
cooperating-process boundary, not isolation against same-privilege process
injection, parent spoofing or installed executable replacement.

Capture requires the matching `xlflow-excel-bridge.exe` apphost. The release
build script publishes a self-contained single-file executable, and normal Go
bridge selection uses the first usable existing candidate in list order: repository
`artifacts/publish/win-x64` apphost then DLL, repository `bin/Release/net8.0/win-x64`
apphost then DLL, repository `bin/Release/net8.0` apphost then DLL, repository
`bin/Debug/net8.0` apphost then DLL, then sibling apphost, extensionless binary
and DLL (including the resolved executable's sibling candidates). A repository
DLL can therefore precede a sibling apphost.
If `dotnet` is unavailable, an existing DLL is skipped and later candidates,
including a sibling apphost, are considered. A DLL is selected ahead of that
apphost only when its host is available. Capture through `dotnet` fails with
`type_db_capture_worker_failed` before Excel starts. Publish the matching bridge
apphost to `bridge/dotnet/artifacts/publish/win-x64/xlflow-excel-bridge.exe` to use
capture from that checkout; apphost availability is not inferred from a DLL build.
If only `dotnet xlflow-excel-bridge.dll` is available, capture explicitly fails
with `type_db_capture_worker_failed` before Excel starts; registry import remains
supported. The generic dotnet image cannot prove which bridge assembly owns it.
No automatic installation or trust changes are performed.

The child reports the supplied PID/start-time/image identity over its dedicated
pipe with a per-request nonce and must receive an ACK. The parent compares that
claim to its already owned handle; it never adopts a claimed PID or a new process
found by name/list differences. The child attaches only through NativeOM for that
PID, rechecks its start time/image and resulting Application PID, and has no
CreateObject/active-instance fallback. Existing user Excel instances are never
targets. The normal result channel is bounded, and a result alone is insufficient:
the child must exit successfully and the actual parent-owned Excel must exit.

The post-validation supervised operation has a fixed 60-second deadline.
Worker and owned-owner standard streams are explicitly isolated from the CLI;
output/error drains use bounded buffers and are canceled/disposed during owned
cleanup. Console cancellation remains active through inspected-copy disposal,
and is checked before accepting success without replacing an earlier failure.
Process fixtures use an independent watchdog for protocol controls. Their logical
hang clock advances only after an atomic fixture phase signal, so startup delay
cannot satisfy a hang assertion or turn a nonce error into an expected timeout.

ZIP preflight rejects multiple end-record signatures in the scan window, including
non-EOF-aligned records that .NET 8 can select instead of the bounded directory.
Ordinary comments without an alternate signature remain supported. Opaque allowed
image parts are not XML-inspected: the effect in Excel of a worksheet relationship
targeting such a part remains unverified. Synthetic declaration-policy controls
are not evidence of Excel's interpretation, and no dangerous workbook is opened
to establish it. NativeOM-before-first-workbook availability on other Office builds
and Click-to-Run/resource-suffix behavior also remain explicit runtime limits.
The deadline and linked cancellation are checked again after owned Excel exit,
before a result is accepted. Parent-accessed pipe streams are explicitly closed;
failure cleanup cancels pending I/O and aborts the pipe before disposing a writer
so cleanup does not perform an unbounded buffered flush. A failed temporary-copy
deletion preserves an existing capture error and process-exit confirmation and
reports the residual path; a deletion-only failure prevents publication.
Cooperative cancellation (including a delivered console cancellation event)
is distinct from timeout. Failed handshake, child crash, NativeOM/Open/COM or
cleanup stalls stop the child and the exact owned Excel; each termination is
waited for up to five seconds. Windows termination/wait uses the original kernel
handles, preventing PID reuse from redirecting cleanup. No process trees, name
scans, other Excel instances or unknown owners are killed. Publication is still
under the existing directory lease, but no old generation is removed and no new
metadata/inventory/manifest is published until result and owned exit are confirmed.

Failures use `type_db_capture_timeout`, `type_db_capture_canceled`,
`type_db_capture_protocol_invalid`, `type_db_capture_worker_failed` or
`type_db_capture_cleanup_failed`, in the existing metadata environment-failure
exit category. Null messages, malformed JSON, truncated frames and oversized
frames are protocol failures; a worker closing its channel without sending any
frame remains a worker failure. Details report cleanup confirmation and known owner/worker
identities. Cleanup failure is never reported as success. Preflight/registry
errors retain their existing import error behavior. File inspection, OS process
creation and abrupt termination of the supervising bridge/OS are not a hard
real-time or crash-recovery guarantee; forcibly killing only that supervisor is
not equivalent to its cooperative cancellation. No user trust settings change.

It reads the saved project's ordered References, closes without saving and requires
confirmed owned-process cleanup. It neither changes VBIDE trust nor changes
the workbook. `--reference-workbook` replaces `--library` target selection;
without it the existing registered-library selection remains the default and
does not produce a project inventory. `init` still retains an existing fresh
cache; use `refresh` when the workbook's references change.

The snapshot records name/GUID/major/minor/broken and obtains LCID from the
loaded source TLIBATTR. DLL resource registrations and Office virtual paths
are only locators: actual GUID/version/LCID must still match. A different
registered version is never substituted. `reference-inventory.<generation>.json` contains
`complete` (the enumeration only) and ordered `references`; the manifest is
still not a project inventory. Consumers must explicitly apply this snapshot
to its matching project. Broken/failed imports cannot create coverage; a
manifest can contain only the successfully imported libraries while the
inventory retains the full reference list. `IsBroken` is read first; an unknown
broken identity uses `BrokenReferenceN`, empty LibID, zero versions/LCID and
`broken:true`, without reading unreliable properties. A non-broken source that
cannot be loaded retains its readable identity with `lcid:null`,
`source_unavailable:true` and a reason, is excluded from import, and makes the
inventory `complete:false`. Null does not assert LCID zero. Adapters unable to
represent unknown identities must retain overall incompleteness while keeping
the order and positives for representable references, without reinterpreting
placeholders as exact identities.

Worker and publisher share a native-source gate, also applied to registry-only
import. Before file/locator/native access, it requires a syntactically local
absolute source matching the exact GUID/version registration in this process's
registry view and platform (`win64` or `win32`); publisher additionally requires
the selected LCID. Other views/platforms and newer registrations are not tried.
UNC, device, relative, ambiguous, unregistered and mismatched paths are refused
without probing those paths. DLL resource suffixes come only from that exact
registration; a suffix may be omitted only when the matching locale/resource is
unambiguous. Multiple distinct matching candidates are refused before file or
native access, rather than choosing the first LCID. Duplicate identical entries
do not create ambiguity; a distinguishing explicit suffix can select its exact
candidate. The loaded identity/locale must match. Whether VBIDE actually omits
the suffix for a multi-resource source remains unverified by pure controls.

Captured sources require major version greater than zero in both worker and
publisher, before registration/file/native access. Exact registered major zero
is unavailable with null LCID for capture, matching the existing strict captured
snapshot/byte-adapter policy. Registry-only import (no captured source path) and
explicit hand-written project references retain their major-zero contracts.
Null worker source paths never select the registry-only mode.

The physical file must be on a fixed local volume, without existing reparse
ancestors, and its handle's final path must match the registered path. Path
aliases are not silently canonicalized into approval. A read lease prevents
ordinary file writes/replacement during load/extraction. Only directly matching
registered physical C2R paths are supported; virtual-path relocation is not
guessed. No arbitrary source allowlist or fallback is introduced. This narrows
compatibility: unregistered native sources (including some implicit VBA library
versions) and unsupported virtual paths become `source_unavailable`, with null
LCID and incomplete inventory. Other accepted references retain positives;
overall incompleteness disables unqualified negative proofs. Publisher rechecks
registration and propagates failed reloads into unavailable/incomplete inventory.

Registry membership is not signature or content trust. The registration is
observed afresh in each participant, not pinned across capture/publication;
same-path content changes can pass if identity still matches. Ordinary read
leases and ancestor checks do not isolate same-privilege registry/ancestor races
or bind separate source bytes to the inspected workbook. Publisher reload and
extraction remain outside the supervised capture deadline and do not gain a
hard stop guarantee. The gate controls explicit source opens, not OS/COM
transitive dependency resolution. Package preflight is not a general native-code sandbox.
No remote/execution consequence or malformed-workbook Excel interpretation is
claimed as verified by the pure source/delegate controls.

Preserve the manifest and every named output byte-for-byte for Linux use;
verify their SHA256 values before analysis. No Excel/COM/network is required
for the reader. Local generation does require Windows Office and trusted VBIDE
for workbook reference capture; it does not solve Office-free initial catalog
generation. Office-derived complete catalogs are private validation data, not
redistributable artifacts under the documentation source license. Do not put
them in Git, PR attachments, CI artifacts or release assets. Redistribution
needs separate evidence. The embedded distributable baseline remains partial.

## Remaining full-namespace research

The original unqualified Linux typo acceptance remains open for these concrete
reasons and candidate sources:

| Candidate                                                                                                                                                     | Evidence and achievable guarantee                                                                                        | Remaining gap                                                                                                                                                                                                                       |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| MicrosoftDocs/VBA-Docs                                                                                                                                        | Pinned CC BY 4.0 source provides selected public API tables and signatures.                                              | Documentation does not assert exhaustive library/version globals, aliases, hidden or app-object names.                                                                                                                              |
| [MS-VBAL section 6](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/4cd3da98-9d7c-465f-b412-fef052aff35f) | Normative VBA standard-library entities are required in conforming environments.                                         | Does not specify Excel, Office, MSForms or third-party host namespaces; a full producer still needs implementation and source/license review.                                                                                       |
| [NetOfficeFw/NetOffice](https://github.com/NetOfficeFw/NetOffice)                                                                                             | MIT source has Excel/Office enums, interfaces, modules and version annotations.                                          | The inspected untruncated main tree has no VBA or MSForms source (MSForms signing keys are not a symbol catalog); exhaustive VBA visibility and exact TypeLib-version mapping remain unaudited. No NetOffice data is imported here. |
| Local TypeLib exporter                                                                                                                                        | Revision 5 can audit a bounded source-derived value-name superset and exact project references for private portable use. | Positive/type catalogs remain partial; product-derived full metadata redistribution basis is not established by a documentation license.                                                                                            |

Possible next steps are an audited complete producer with explicit local
coverage, or a separately justified distributable complete namespace source for
each supported baseline library. Unknown third-party references must still keep
unqualified misses incomplete. Passing static analysis never guarantees VBE
compilation or successful execution.
