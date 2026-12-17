# Portable reference metadata

Issue #1023 supplies portable positive symbol knowledge and an explicit absence
contract for Issue #1022. Analysis loads pure-Go embedded JSON, with no runtime
Excel, COM, network, registration, paid service or account dependency.

## Loading and compatibility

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
the exact library identity/version/LCID. Broken references and unknown versions are
unavailable, even when their names match familiar libraries. Name prefixes never
imply library membership. The manifest describes collected metadata, **not** a
project's references. Consumers must obtain references from an authoritative
project/workbook inventory; absent that, pass `Complete: false`. Do not invent
references from source spelling, installed libraries, or the portable baseline.
In this metadata-only change, callers supply `ReferenceInventory` directly to
`LoadForProject`; production consumers still use the legacy loader. The separate
Issue #1022 consumer integration plans explicit `[semantic] references_complete`
and ordered `[[semantic.references]]` entries with these identity fields. Those
keys have no effect in this metadata-only branch until that integration is
included. Without an authoritative inventory, pass `Complete: false`. Setting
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
Legacy importers do not emit this assertion. Missing evidence leaves coverage
partial. An explicitly supplied digest that does not match the output rejects
that generated output entirely, including positive declarations. When an assertion covers either namespace, the local
output stands alone rather than silently mixing portable additions into its
asserted name set.

The reader compares the manifest bytes before and after reading all selected
outputs. If the manifest changes or becomes unreadable, it discards every
generated declaration from that attempt and returns portable fallback with an
incomplete-resolution warning. Stable legacy outputs without digests remain
usable for positives. This check alone cannot detect an already mixed snapshot
left by competing writers, so the Windows producer also serializes publication.

The TypeLib importer holds a cross-process named mutex for the entire synchronous
cleanup/import/output/manifest operation. Its key uses the full output path with
trailing separators removed and Windows case folded. Acquisition and release
must stay on the same thread; cancellation while waiting does not touch files,
and an abandoned owner is recovered before ordinary stale-generated cleanup.
Different canonical directories are independent. This is lexical path identity;
physical junction/symlink alias unification is not claimed.

Every published output has a fresh `.<32-hex-generation>.generated.json` suffix,
and `manifest.Output` names that exact generation. Existing cleanup remains
limited to `*.generated.json` and `manifest.json`; unrelated files are preserved.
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

These guarantees apply to the cooperating producer protocol. A third-party or
older producer that bypasses it, overwrites stable names, and supplies no digest
still needs a publication/generation agreement; successful loading is not proof
of compatibility or namespace completeness. No filesystem transaction or
retention of every old generation is promised.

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

The portable baseline is manually curated schema-v1 JSON, not an unrecorded COM
snapshot. To update it, pin an authoritative documentation source revision,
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
collection sequentially with other oracle work. A future complete producer must
record library identity/version/LCID, source build, extraction algorithm revision,
namespace visibility rules and byte digest, audit omissions, and independently
verify redistribution evidence before distributing extracted data. Existing
`TypeLibImporterService.ImportLibrary` loops `GetTypeInfoCount`, but only exports
enum VARDESC constants, stores module functions as members and does not preserve
global-publication flags. It also excludes hidden/restricted members. Converting
those outputs to a full values namespace without extending/auditing extraction
would be unsound.
The current importer target list also lacks VBA and stdole, so `--library all`
is not an exhaustive description of the default Excel project's references.

## Remaining full-namespace research

The original unqualified Linux typo acceptance remains open for these concrete
reasons and candidate sources:

| Candidate                                                                                                                                                     | Evidence and achievable guarantee                                                | Remaining gap                                                                                                                                                                                                                       |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| MicrosoftDocs/VBA-Docs                                                                                                                                        | Pinned CC BY 4.0 source provides selected public API tables and signatures.      | Documentation does not assert exhaustive library/version globals, aliases, hidden or app-object names.                                                                                                                              |
| [MS-VBAL section 6](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/4cd3da98-9d7c-465f-b412-fef052aff35f) | Normative VBA standard-library entities are required in conforming environments. | Does not specify Excel, Office, MSForms or third-party host namespaces; a full producer still needs implementation and source/license review.                                                                                       |
| [NetOfficeFw/NetOffice](https://github.com/NetOfficeFw/NetOffice)                                                                                             | MIT source has Excel/Office enums, interfaces, modules and version annotations.  | The inspected untruncated main tree has no VBA or MSForms source (MSForms signing keys are not a symbol catalog); exhaustive VBA visibility and exact TypeLib-version mapping remain unaudited. No NetOffice data is imported here. |
| Existing local TypeLib exporter                                                                                                                               | Identifies registered libraries and captures many types/members/constants.       | Current global-value omissions above; product-derived full metadata redistribution basis is not established by a documentation license.                                                                                             |

Possible next steps are an audited complete producer with explicit local
coverage, or a separately justified distributable complete namespace source for
each supported baseline library. Unknown third-party references must still keep
unqualified misses incomplete. Passing static analysis never guarantees VBE
compilation or successful execution.
