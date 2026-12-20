# Portable Tier 2 catalog contract

Issue #1045 extends the #1043 public-source pipeline with an independent bundle
at `scripts/portable-catalog/tier2`. Its output and provenance are separate from
Tier 1 and from legacy curated data. The existing resolver/schema/publication
contract in [portable metadata](portable-metadata.md) remains authoritative.

Only pinned public documentation selected under its retained CC BY 4.0 notice
is a generation input. The explicit allowlist binds full upstream and selected
hashes, transforms, ownership, signatures and deliberate omissions. Public
NetOffice numeric enum sources and their MIT notice are a separately hashed
research crosscheck; wrapper helpers, overloads and Office product-version
annotations are not COM API/identity facts. Private TypeLib captures, binaries,
interop assemblies and product-extracted catalogs are never accepted inputs.

Office uses the existing bounded 2.8 / LCID 0 profile. Scripting lacks audited
source-to-exact-profile evidence and therefore gains no scoped runtime profile.
The unscoped builtin database can carry its positive API facts while a scoped
unavailable Scripting reference remains Incomplete with actionable warnings.
Adding a source profile requires independent identity/version/LCID and
applicability review; documentation dates and product versions cannot substitute.

The generator reuses Tier 1 constant/selection/signature parsing and preserves
casefolded receiver and cross-method/property conflict rejection. New defaults,
aliases, assignability and namespace completeness assertions are rejected rather
than guessed. Legacy signatures/defaults retain their original provenance when
public documentation does not establish their full precise COM contract.
Scripting part tables establish parameter order and optionality; precise types
not stated by the documentation remain Variant. New Item methods alone do not
establish default-member status.

Use the shared producer loader's digest of the exact parsed lock snapshot,
rather than reopening the lock for provenance after projection. Case-only equal
member duplicates retain the first spelling; incompatible kinds remain errors.
Tier 2 does not support global-namespace receiver assertions and rejects them
instead of silently ignoring a conflicting profile. Member category validation
and cross-category conflict rejection remain in place before publication.

The Tier 2 and shared generator hash fields identify startup-observed file
snapshots. Check both files before and after generation; reuse the producer's
shared-file check and reject detected drift before publishing outputs. This is
not authentication of Python loader inputs or executed bytecode. Changes before
the startup observations, ABA changes restored between checks, and changes after
the final check are outside the guarantee. Do not claim complete self-attestation
or replace stable-checkout offline regeneration with these bounded checks.

The source conflict `SoftEdgeTypeMixed` versus `msoSoftEdgeTypeMixed` is recorded
and omitted, rather than silently rewriting either spelling. The `msoIgxGraphic` versus
NetOffice `msoSmartArt` discrepancy at value 24 is also omitted without inventing
an alias. Forms `Column`
documentation does not establish TextStream.Column. `Office.xlThin` from an old
corpus-demand inventory does not establish Office ownership. Regression controls
protect all three boundaries.

All emitted types remain curated/incomplete. Reference inventory completeness,
namespace completeness, project binding completeness and measured hit rates
remain distinct. High demand coverage and deterministic regeneration never
authorize new missing-name errors. Unknown names, incompatible versions/locales,
broken or omitted references, and unavailable MSXML metadata stay Incomplete.

The generator guide documents source paths, redistribution, scope and commands:
[Tier 2 generation](../../scripts/portable-catalog/tier2/README.md). Tests must
verify input/output/producer integrity, offline deterministic reproduction,
legacy preservation, reference order and aliases, exact identity/version/LCID,
optional arguments, RW properties, defaults and collections. No COM/VBE execution
is part of generation, ordinary tests or CI. Windows production LSP must not be
used for this lane's smoke tests while #1051 remains unresolved.
