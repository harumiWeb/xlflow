# ADODB.Stream.Mode partial catalog

A2 is independent of the [A1 bundle](portable-adodb-stream-catalog.md) and leaves
all 342 preceding source/producer/data/provenance paths unchanged. Its
[source contract](../../scripts/portable-catalog/adodb-stream-mode/README.md)
defines pinned selections, licenses, strict two-table roles, exact literals,
per-file publication and drift limits.

## Bounded facts

Stream.Mode has no parameters and returns ADODB.ConnectModeEnum. Its nine Long
constants are adModeUnknown=0, adModeRead=1, adModeWrite=2, adModeReadWrite=3,
adModeShareDenyRead=4, adModeShareDenyWrite=8, adModeShareExclusive=12,
adModeShareDenyNone=16 and adModeRecursive=4194304. Existing enum_group loading
synthesizes the enum type. There is no new ProgID/default/collection assertion.

The primary ADO table and WFC equivalent table are selected separately. WFC values
are never inferred; recursive has no equivalent there. Unknown sections, extra
tables, HTML directives and non-allowlisted attributes fail before either output
changes. ASCII exact literal checking precedes the unchanged number helper.

## Applicability and compatibility

Only historical unscoped compatibility and explicitly supplied metadata may use
these curated positives. Same-arity unscoped Mode correction/fill is intentional:
generated returns, access and summaries may change. No new priority rule exists.
Compatibility-map constants can differ from first-identity candidate APIs on
generated collisions, as already occurs in A1. Consumers are not silently unified.

Scoped matching local metadata remains authoritative, including alternative
returns, read-only/summaries, values and omissions. NoRef, unknown profiles,
uncertain/mismatched versions/LCIDs, broken/unrelated references stay Incomplete
and gain no facts. Portable-only ignores local caches. Missing partial metadata
cannot prove absence or justify new errors. Batch and standalone constant callers
retain #1068's reference adapter; literals and applicable local constants keep
their existing checks. Shadowing and reference order are unchanged.

## Evidence boundary

The property cannot express open/closed state; writable metadata is not a promise
that writing an open stream succeeds. Enum presence does not validate Stream
flags/combinations. A1 raw JSON still omits Mode; the merged A2 catalog deliberately
includes it. Every other A1 omission and old strict negative remains unchanged.

Acceptance covers synthetic authority/scope/constant consumers, owning suites,
twice-per-OS offline equality and isolated Linux CLI/stdio. It does not establish
real-code binding accuracy, VBE compilation, a complete parser/native oracle,
all gold/inventory, 1199 causality or whole-product performance. Open/SaveToFile
and CopyTo evidence, MSXML licensing, new profile/LCID qualification and the
broader parent #1045 remain unfinished.
