# ADODB.Stream.Mode A2

This independent positive-only bundle adds one property, Stream.Mode returning
ADODB.ConnectModeEnum, and nine Long constants. It uses the existing historical
unscoped loader. It adds no reference profile, COM identity/version/LCID assertion,
automatic reference, default member, collection hint or runtime rule.

## Sources and attribution

The immutable lock retains twelve selections: five factual sources and seven
complete license/notice texts with the established whitespace normalization.
Microsoft Corporation and contributors' VBA-Docs revision
`98410e36dbec545ad507cbca370a13c1b948b881` supplies the Stream C++ get/put declaration.
ADO documentation revision `eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5` supplies Mode
and ConnectModeEnum. NetOffice revision
`193ef43d3185c93a82a197e9f773b1f130e3d53c` corroborates the Stream wrapper property
and enum values. Documentation is CC BY 4.0; code is MIT. NetOffice is MIT,
copyright Sebastian Lange and Jozef Izso. Original LICENSE, LICENSE-CODE,
ThirdPartyNotices and NetOffice LICENSE.txt texts are in `inputs/license-*.txt`.
Selection, normalization and metadata projection are modifications; no endorsement
is implied. SupportByVersion is not independent COM/LCID qualification evidence.

The primary table supplies exactly nine literals. Its recursive literal
`0x400000` is converted by the unchanged number helper to `4194304`. ASCII syntax,
exact reviewed literal/value pairs and signed-Long bounds are checked. The
separate one-column ADO/WFC equivalent table is verified by role and excluded
from value evidence, including its explicit lack of a recursive equivalent.

## Offline generation

```sh
python scripts/portable-catalog/adodb-stream-mode/generate.py check
python scripts/portable-catalog/adodb-stream-mode/test_generate.py -v
python scripts/portable-catalog/adodb-stream-mode/generate.py generate
```

Raw and selected source identities are compiled into a narrow allowlist. A source
update requires a reviewed new selection and matching code/lock changes; simply
rehashing a modified lock is rejected. This is not a general Markdown, C# or HTML
parser. The primary three-column and WFC one-column tables have distinct roles.
Unknown sections, duplicate/third tables, processing instructions, CDATA, comments,
declarations, tags and attributes fail closed. The independent grammar leaves
A1's strict selector unchanged. Tests also use a deliberately private rehashed
producer to exercise grammar rejection beyond the immutable-hash gate.

Every source/license/member is validated before output publication. Both prior
outputs survive invalid-input rejection. Each replacement is atomic; the pair is
**not a two-file transaction**. Startup/late producer snapshot checks do not
authenticate Python loader input or prevent every unobserved change/restore race.
The provenance records the exact parsed lock bytes and producer/output hashes.

## Authority and limits

The historical unscoped generated-first/curated-after policy intentionally permits
same-arity Mode return/access/summary correction and missing-member fill. It does
not promise that every generated field survives. Scoped matching local metadata
stands alone: Object/Long/String returns, read-only, summaries, value 300 and
missing members/constants remain local. Portable-only ignores generated caches.
NoRef, unknown/mismatched version/LCID, broken or unrelated references gain no A2
positives; incomplete metadata is not absence evidence.

Existing unscoped constant consumers retain different collision contracts:
DB.Constants/ResolveConstant can expose curated adModeReadWrite=3 while
ConstantCandidates/ResolveConstants/AllConstantsList retain a generated value 300.
A1 already has the same shape (adTypeBinary map=1 versus generated candidate=400).
No priority or consumer normalization is introduced. Local scoped values retain
their own authority; reference order and shadowing remain unchanged.

Mode is read/write while closed and read-only while open in the documentation;
this metadata cannot model that state. Enum availability does not assert that
every flag/combination is valid for Stream. Open/SaveToFile/CopyTo, MSXML and new
profile/LCID qualifications are omitted. The one lexical Mode source candidate
is late-bound With code, not measured binding improvement. Complete gold,
inventory, native/VBE oracle, 1199 causality and whole-product performance remain
outside this slice. See the [consumer contract](../../../docs/specs/portable-adodb-stream-mode-catalog.md).
