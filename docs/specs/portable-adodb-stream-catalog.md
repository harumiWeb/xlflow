# ADODB.Stream portable partial catalog

The A1 source bundle is described in
[its README](../../scripts/portable-catalog/adodb-stream/README.md). It ships
`zz-portable-adodb-stream.json` with separate provenance, leaving every prior
catalog, generator, source and provenance record unchanged. Source selection and
generation are developer-only; runtime consumes checked-in JSON through the
existing DB loader.

## Applicability and authority

The Stream class and twelve members, eight constants in four real enum groups,
and ProgID are curated historical-unscoped positives. The existing compatibility
loader and explicitly provided metadata may use them; no new scoped ADODB
profile, identity/version/LCID guess or automatic reference is added.

Complete empty references (NoRef), unsupported/unknown profiles, uncertain or
mismatched version/LCID, broken references and unrelated configured libraries
must not acquire Stream type/member/constant/ProgID facts from the bundle.
Missing metadata stays Incomplete, never an absence proof. An applicable local
metadata manifest remains its own authority: an omitted ReadText does not gain
embedded ReadText, and local values and configured reference order retain their
priority. Portable-only LSP deliberately ignores generated cache files; a normal
CLI local-metadata positive is not portable-only qualification evidence.

Batch constant folding and standalone constant-write/array fallback use the
existing reference adapter from #1068. Gate evidence from that prerequisite is
distinct from observations made after adding this catalog. Unknown external
values must not produce new constant-bound/write errors; local literals and
known applicable values retain their existing checks.

## Bounded metadata

Close, Read, ReadText, Write, WriteText and LoadFromFile are the six methods.
Charset, Position, Type, Size, EOS and State are the six properties. Only the
last three have read-only assertions. Read/ReadText count and WriteText Options
are optional, with no stored defaults. No default member or collection hint is
added. No runtime stream state, path existence, large-stream precision, non-null
return or passing-mode promise is implied by the schema fields.

Open, SaveToFile and CopyTo named arguments need separate evidence. Mode is
excluded from A1's raw projection and supplied separately by the
[A2 contract](portable-adodb-stream-mode-catalog.md). SetEOS, wrapper-only aliases
and helpers remain excluded. MSXML redistribution and
independent VBIDE/ADODB LCID qualification remain #1045 work. Do not infer
complete Office-free early binding, full namespace support or semantic-gold
accuracy from this partial increment or its lexical prioritization.

## Generation and verification boundary

The lock pins three eligible public repositories, complete original license
notices, upstream and selected hashes, literal evidence, ownership and a strict
allowlist. HTML enum structure, duplicate values/identifiers, expressions,
unsupported signatures/optionality/access/evidence and license/source drift
must fail before either previous output is modified. Validation completes in
memory; output replacements are individually atomic and are not a paired
filesystem transaction. The README retains startup-hash and late-drift limits.

Acceptance uses twice-per-OS offline byte equality, paired sentinel controls,
existing consumer tests, scoped negatives and unscoped/explicit metadata
positives, shadow/reference order and exact-head isolated Linux CLI/stdio.
VBE compilation, every analyzer stage, complete semantic gold/inventory/oracle,
1199 timeout causality and whole-product performance remain unverified by these
bounded checks. No Office/COM execution or private TypeLib input is required.
