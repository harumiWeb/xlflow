# VBIDE component collection B1

This independent bundle supplies three curated members and one intentional
getter refinement through the existing historical unscoped compatibility loader.
It does not qualify a VBIDE portable reference profile or complete a namespace.

| Receiver           | Member       | Bounded fact                                           |
| ------------------ | ------------ | ------------------------------------------------------ |
| VBIDE.VBComponents | Import       | required filename As String, returns VBIDE.VBComponent |
| VBIDE.VBComponents | Count        | Long, read-only, no arguments                          |
| VBIDE.VBComponent  | Export       | required filename As String, no asserted return        |
| VBIDE.VBProject    | VBComponents | existing Object return refined to VBIDE.VBComponents   |

VBIDE.VBComponents is a new collection type. No Item, default member, element
type, enumerator, ProgID, global object or upstream Excel/VBE root is added.
Existing VBComponent.CodeModule metadata can be reached from a typed component;
this does not establish binding of arbitrary real-world Application.VBE chains.

## Sources and attribution

The lock pins Microsoft Corporation and contributors' VBA-Docs
`98410e36dbec545ad507cbca370a13c1b948b881` and NetOffice
`193ef43d3185c93a82a197e9f773b1f130e3d53c`. Documentation is CC BY 4.0; code and
NetOffice are MIT (Sebastian Lange and Jozef Izso). Original LICENSE,
LICENSE-CODE, ThirdPartyNotices and NetOffice LICENSE.txt texts are retained in
`inputs/license-*.txt` using established whitespace normalization. Selections,
normalization and metadata projection are modifications; no endorsement is implied.

Nineteen inputs retain original and selected SHA256 identities. Primary Import,
Export, Count, component/collection and getter sections provide VBA facts;
NetOffice corroborates receiver ownership, required String and typed returns.
The actual member declarations are in `_Old` classes. Separate modern/class
inheritance selections retain that chain. SupportByVersion attributes are not
independent COM identity/version/LCID evidence. Export's managed void is not
projected as a native-return guarantee. Passing modes and defaults are unasserted.

## Selection and publication

The selector accepts one exact primary section or wrapper owner/member block.
The generator admits only the compiled immutable raw/selected identity allowlist,
so rehashing modified syntax, ownership, licenses or unknown structures in a
lock does not accept a new source. This intentionally requires code review when
updating source selections; it is not a general Markdown/C# parser. No examples,
wrapper overloads, helpers, collection indexing or namespace completeness are
inferred from the selected public files.

```sh
python scripts/portable-catalog/vbide-components/generate.py check
python scripts/portable-catalog/vbide-components/test_generate.py -v
python scripts/portable-catalog/vbide-components/generate.py generate
```

Generation/check are offline. Maintenance `fetch` requires an already valid
locked bundle and verifies all upstream/selected hashes before replacing inputs.
Every member/profile/input is validated in memory before publishing either
output. The replacements are individually atomic, **not a two-file filesystem
transaction**. Startup/late generator snapshot guards cover observed changes
after module load; they do not authenticate Python loader input or prevent all
unobserved change-and-restore races. The lock hash identifies the exact parsed
bytes. Existing catalog/provenance files remain independent.

The legacy embedded getter is copied from its fixed baseline and only ReturnType
is changed. A changed legacy baseline fails closed until that delta is reviewed.
No other embedded getter parameter, flag or summary is dropped.

## Applicability and compatibility

The legacy unscoped loader loads generated data first and curated data afterward.
B1 explicitly retains its same-arity corrections and omitted-member fills:
generated Import/Count returns, Count access and summaries can be replaced, and
omitted Import/Count/Export can be supplied. This is an intentional metadata
change, not a claim that all unscoped generated member fields remain unchanged.
The existing arity/ParamArray protection remains; no new priority rule is added.

Scoped matching explicit local VBIDE metadata stands alone: Object/alternative
returns, summaries and missing members are preserved. NoRef, unknown profile,
unknown/mismatched version/LCID, broken and unrelated references gain no B1
positives and remain Incomplete. Partial misses cannot prove absence. Explicitly
provided analyzer metadata is caller-owned, not reference discovery.

See the [consumer contract](../../../docs/specs/portable-vbide-components-catalog.md).
VBE compilation, a complete parser/native oracle, all semantic gold/inventory,
1199-procedure causality and whole-product performance are outside this slice.
