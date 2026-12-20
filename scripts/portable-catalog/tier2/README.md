# Portable Tier 2 Office and Scripting catalog

This developer-only bundle extends the pinned Tier 1 pipeline without changing
its generator, source lock, output, or runtime resolver. Python 3.12+ and the
checked-in inputs suffice; generation never accesses the network or Office.

```powershell
rtk python scripts/portable-catalog/tier2/generate.py generate
rtk python scripts/portable-catalog/tier2/generate.py check
rtk python scripts/portable-catalog/tier2/test_generate.py -v
```

`--inputs` and `--output` allow isolated reproduction. All inputs and source facts
are validated before either output is replaced. Replacement is atomic per file;
commit the data and provenance together. Only the explicit `fetch` subcommand
accesses the network. It stages the entire download, verifies upstream and
selected hashes, and uses the immutable VBA-Docs revision below.

Tier 2 reuses the producer's validated lock and digest from the exact bytes
parsed, so an intervening lock edit cannot relabel earlier source facts with a
later lock hash. Equal member signatures that differ only in name casing keep
the first spelling. Conflicting receiver kinds and unsupported global-namespace
assertions are rejected; method/property category conflicts remain fail-closed.

Generator identities are file hashes observed at module startup. Generation
checks both the Tier 2 script and shared producer against those observations
before and after projection, reusing the producer's shared-file drift guard.
Detected drift aborts before output replacement. This does not authenticate
Python's loaded code: changes before observation/loading, ABA replacements
restored between checks, and changes after the final check are outside this
bounded check. Stable-checkout offline regeneration remains required.

## Source contract and attribution

Microsoft Corporation and contributors' documentation at
[VBA-Docs revision 98410e3](https://github.com/MicrosoftDocs/VBA-Docs/tree/98410e36dbec545ad507cbca370a13c1b948b881)
supplies 83 selected inputs. Content is licensed under
[CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). Original `LICENSE`,
`LICENSE-CODE`, and `ThirdPartyNotices` are retained in `inputs/`; code examples
are not imported. Source selections and the conversion into identifiers, values,
and signatures are modifications. No endorsement is implied.

`sources.lock.json` records every upstream path and full SHA-256, selection
transform and selected SHA-256, explicit ownership and projection. The embedded
`portable-tier2-provenance.json` binds those facts, the shared Tier 1 parser and
Tier 2 producer hashes, source lock, output bytes, omissions, and retained legacy
facts. The original curated and Tier 1 provenance files remain unchanged.

[NetOffice revision 193ef43](https://github.com/NetOfficeFw/NetOffice/tree/193ef43d3185c93a82a197e9f773b1f130e3d53c)
is an independent research crosscheck only. Its
[MIT notice](https://github.com/NetOfficeFw/NetOffice/blob/193ef43d3185c93a82a197e9f773b1f130e3d53c/LICENSE.txt)
credits Sebastian Lange (2011–2018) and Jozef Izso (2015–2022).
The lock records exact hashes of this notice and 17 public enum sources. No
NetOffice wrapper source, overload, helper, binary, or product-version attribute
is projected into the generated catalog. NetOffice Office product versions are
not TypeLib identity versions or LCIDs.

## Coverage and deliberate boundaries

The output adds 398 constants (389 Office and nine Scripting), across 16 newly
emitted Office enum groups, and 47 members on seven types. MsoTriState's five
existing constants are retained separately. Office common enums cover file
dialogs, shapes, controls, editing, z-order, and presentation effects; FileDialog,
FileDialogFilter, FileDialogFilters and SelectedItems gain reviewed members.
Scripting adds Dictionary.Key, path/file/folder operations and TextStream reads,
skips, end-of-stream flags and line metadata. Existing Dictionary methods,
defaults, aliases, collection hints, and richer curated parameter types retain
their original provenance and signatures.

Office uses the **existing** bounded `{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}`
2.8 / LCID 0 fallback profile. The Forms reference fixtures establish that
identity, not applicability to every installed Office version. No new profile
or project reference is installed by embedding data.

Scripting documentation establishes ownership but does not independently bind
its APIs to an exact LIBID/version/LCID profile. This change therefore exposes
**no new scoped Scripting profile**: scoped references without applicable local
metadata continue to return Incomplete with warnings. The additions are
available in the historical unscoped builtin database. Do not describe these as
scoped Scripting acceptance or a complete Office-free early-binding solution.

Untyped Scripting part-table arguments use Variant; a documented string or
Boolean is projected only where explicit. Unspecified precise returns remain
Variant. Optionality and property read/write support come from the selected
syntax/tables and explicit access wording. Numeric Settings tables do not invent
Scripting enum identities. Existing default members are preserved, and new Item
methods do not imply default-member status. FileDialogFilters is explicitly
documented as a collection; it gains no invented enumerator/helper methods.

The pinned MsoSoftEdgeType documentation spells one entry `SoftEdgeTypeMixed`,
where NetOffice spells `msoSoftEdgeTypeMixed`. Neither spelling is newly emitted.
The `msoIgxGraphic`/`msoSmartArt` spelling discrepancy at value 24 is likewise
omitted; no alias between them is invented.
The similarly named Forms `Column` page is excluded from TextStream. The original
Office corpus demand includes `Office.xlThin`; that is an Excel constant and is
not added to Office. Tier 3 VBIDE/ADODB/MSXML and unresolved MSXML licensing
remain follow-up work under #1045.

All new types stay `source=xlflow`, `confidence=curated`, and incomplete.
Namespace coverage, reference inventory completeness, project binding
completeness and corpus hit rates are separate contracts. This bundle establishes
positive metadata only; it proves neither arbitrary missing-name absence nor
VBE compile/runtime equivalence.

## Verification

The Python controls cover deterministic offline generation, pinned hashes and
licenses, unsupported sources/owners, numeric syntax/conflicts, casefolded
receivers, cross-category member conflicts, parameter optionality, wrapper helper
rejection, speculative alias/default/completeness assertions, and invalid inputs
preserving previous outputs. Go tests bind producer/source/output digests,
preserve legacy signatures, test optional/read/write/default/collection metadata,
exact version/LCID/identity/broken-reference boundaries, unsupported Scripting,
qualified lookups, reference order and alias collisions.

```powershell
rtk powershell -NoProfile -ExecutionPolicy Bypass -File scripts/dev/go.ps1 test ./internal/vbadb ./internal/typedb ./internal/semanticrefs -count=1
```

Compare two Windows and two Linux offline output digests. Production CLI/LSP
verification belongs on Linux with an empty HOME/cache and disabled networking;
Windows production LSP is excluded because of bootstrap issue #1051.
