# Portable Tier 3 CodeModule contract

The first Tier 3 slice reuses the existing schema and curated, partial-positive
catalog loader. Eight reviewed VBIDE.CodeModule members are available in legacy
unscoped loading. No runtime schema, binder, severity or completeness change is
part of this slice. Initial Tier 1/2 delivery does not imply complete namespaces.

## Applicability boundary

`semanticrefs.Load` selects historical `LoadForRuntime` only when references are
empty and `references_complete` is false. Production LSP construction uses this
adapter. An authored complete empty inventory instead uses `LoadForProject`.
That loader starts each reference library empty and admits embedded positives
only for exact profiles in `PortableReferences`; VBIDE is deliberately absent.
An unknown VBIDE profile, unknown/mismatched version or locale, broken reference,
NoRef inventory, or unrelated portable references therefore gains no CodeModule
type or member from this bundle. Misses remain Incomplete, never proven Absent.

Explicit local metadata continues to require its matching manifest identity.
For libraries without a portable profile it stands alone: the unscoped bundle
must not fill omitted members. Reference ordering and qualified lookup remain
unchanged. Explicitly supplied analyzer databases remain caller-owned metadata;
they are not evidence that a project references VBIDE. Positive editor metadata
is not reference discovery, VBE compilation or a complete binding proof.

## Source and projection

The [bundle](../../scripts/portable-catalog/tier3/README.md) pins existing public
VBA-Docs revision `98410e36dbec545ad507cbca370a13c1b948b881`, retains CC BY 4.0
attribution and original notices, and records raw and selected hashes. The
property selector requires one exact level-two section, changes only its title
to a page title, and applies the existing example-rejecting reference selector.
Method pages use the existing syntax/parameter selector. The offline projector
checks ownership, allowlisted categories, evidence shape, source syntax, two
column parameter names/types/optionality, returns and explicit read-only facts.

Only CountOfDeclarationLines and CountOfLines assert read-only. Lines does not
assert access mode. DeleteLines count is optional, but neither its default value
nor passing mode is represented. AddFromString is an unchanged legacy stub;
its pinned page omits arguments. Procedure-kind/out parameters, enums, alias,
default and collection additions are excluded. Previous data and provenance
retain their separate origins.

## Verification and remaining work

Offline checks cover deterministic bytes, missing/tampered inputs, missing
license, unsupported syntax/category/type/optionality/return/default assertions,
invalid evidence, duplicate conflicts, equal duplicate deduplication and both
existing output sentinels. Generator snapshots protect changes observed after
module loading; they do not authenticate Python loader input. Publishing the two
validated files is not a multi-file filesystem transaction.

Consumer tests cover unscoped positives and optional/read-only facts, unchanged
legacy members, scoped negative probes, explicit metadata isolation and reference
priority. Independent VBIDE identity/version/LCID qualification remains required
before adding a profile. ADODB expansion and eligible MSXML sources remain open.
Lexical corpus tokens prioritize this slice; they do not measure semantic gold,
precision, false positives/negatives or complete namespace coverage.
