# VBComponent.Type B2

This independent partial bundle supplies the no-argument read-only
`VBIDE.VBComponent.Type` property returning `VBIDE.vbext_ComponentType` and five
Long constants. It uses the existing historical unscoped compatibility loader;
it adds no reference profile, identity/version/LCID assertion or automatic reference.

## Sources and attribution

Seven immutable selections retain three factual sources and four complete
license/notice texts. Microsoft Corporation and contributors' VBA-Docs revision
`98410e36dbec545ad507cbca370a13c1b948b881` supplies the object-specific Type
tables. Documentation is CC BY 4.0 and code is MIT. NetOffice revision
`193ef43d3185c93a82a197e9f773b1f130e3d53c` supplies the get-only declaration and
enum under MIT (Sebastian Lange and Jozef Izso). Original LICENSE, LICENSE-CODE,
ThirdPartyNotices and NetOffice LICENSE.txt are retained in `inputs/license-*.txt`
with the established whitespace normalization. Selection, normalization and
metadata projection are modifications; no endorsement is implied.

The existing B1 primary VBComponent description points to Type; its modern
`_VBComponent` selection inherits `_VBComponent_Old`. This bundle pins the
property on that inherited owner rather than assigning another object's Type
table to VBComponent. The primary Type section has four object roles: Window,
VBComponent, Reference and VBProject. All four tables are checked against exact
reviewed values, but only the component table contributes data. No first-table
fallback or foreign-role value completion is permitted. The component rows are
StdModule=1, ClassModule=2, MSForm=3, ActiveXDesigner=11 and Document=100, all with
the `vbext_ct_` prefix. The wrapper enum corroborates those values and type.
SupportByVersion annotations do not independently qualify COM version or LCID.

## Offline generation and limits

```sh
python scripts/portable-catalog/vbide-component-type/generate.py check
python scripts/portable-catalog/vbide-component-type/test_generate.py -v
python scripts/portable-catalog/vbide-component-type/generate.py generate
```

The lock retains original and selected hashes; compiled source identities reject
rehashing unknown input, licenses, owners or selections. Updating a pin requires
reviewed code and lock changes. This is a narrow Markdown/getter/enum selector,
not a general parser. Unknown non-table text has its own fixed digest. Missing,
duplicate or extra roles/tables, expressions, unsupported type/access, HTML
PI/CDATA/comments/declarations/attributes and evidence drift fail closed. Tests
also use a deliberately private rehashed producer to reach structure checks
past the immutable-input gate.

All validation finishes before publishing either output. Invalid input preserves
both previous outputs; successful replacements are individually atomic, **not a
two-file transaction**. Startup/late producer hashes do not authenticate Python
loader input or prevent every unobserved change/restore race. Provenance records
the exact parsed lock bytes, producer identities, selected facts and output hash.
The preceding 360 source/producer/input/data/provenance paths remain unchanged.

## Applicability and authority

The existing unscoped generated-first/curated-after loader can intentionally
correct same-arity generated Type return/access/summary and fill a missing Type.
This is an explicit compatibility delta, not a promise that every unscoped
generated field survives. Matching scoped local metadata stands alone: alternate
returns, access, summaries, values and omissions remain local. Portable-only
ignores generated caches. NoRef, unsupported profiles, unknown/mismatched
version/LCID, broken and unrelated references gain no B2 facts and stay Incomplete.
Partial misses cannot prove absence or justify new errors.

Constant collision APIs retain their existing distinct contracts: in an owned
unscoped fixture the compatibility map/ResolveConstant can use MSForm=3 while
ResolveConstants/AllConstantsList retain generated=300. No priority or consumer
normalization is added. Qualified lookup, reference order, source shadowing and
the scoped lint adapter remain unchanged.

No Item/default/element/enumerator or upstream Excel.VBE binding is inferred.
The three lexical source sites are late-bound ForEach candidates; they are not
measured code-binding improvement. Remove/Open/SaveToFile/CopyTo discrepancies,
MSXML eligibility, profile/LCID qualification, complete gold/inventory/oracle,
1199 causality and whole-product performance remain outside this slice. The
[consumer contract](../../../docs/specs/portable-vbide-component-type-catalog.md)
defines the bounded acceptance surfaces.
