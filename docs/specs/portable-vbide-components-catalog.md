# VBIDE component collection partial catalog

B1 adds `VBIDE.VBComponents` with Import and Count, and adds VBComponent.Export.
Import/Export each require filename As String. Import returns VBIDE.VBComponent;
Export has no asserted return. Count is Long/read-only. The existing embedded
VBProject.VBComponents getter changes Object to VBIDE.VBComponents, preserving
every other existing getter parameter, flag and summary.

## Applicability and accepted delta

No loader, binder, schema, reference profile, LCID, severity or absence rule is
changed. The [source bundle](../../scripts/portable-catalog/vbide-components/README.md)
uses the historical unscoped compatibility policy also used by CodeModule/A1.
Generated data is loaded before embedded curated data; existing same-arity
corrections and gap fills remain intentional. B1 can replace unscoped generated
Import/Count returns and summaries, assert Count read-only, and fill missing
Import/Count/Export. The getter precision change is an explicit additional delta.
Do not describe this as unchanged unscoped generated metadata or a new general
generated-over-curated authority guarantee. Existing fewer-argument/ParamArray
protection is unchanged.

In contrast, scoped matching explicit-local VBIDE metadata stands alone. Its
Object or alternative returns, summaries and omitted members must not be
overwritten or supplemented by B1. Configured reference order and qualified
lookup remain unchanged. NoRef, unknown profile/version, mismatched version or
LCID, broken and unrelated references gain no B1 positives and remain Incomplete.
An omitted member is not evidence of absence. Supplied analyzer metadata does
not prove the corresponding reference exists.

## Source and consumer boundaries

Primary VBA documentation and NetOffice declaration/inheritance selections are
pinned, attributed, hashed and independently bundled. NetOffice `_Old` member
ownership corroborates the primary pages; support attributes do not establish
portable LCID/version applicability. Source selectors and fixed identities reject
unreviewed changes rather than guessing signatures. Outputs are separately
atomic after complete validation, not a paired filesystem transaction.

The collection kind asserts no Item/default/element/enumerator metadata. No
Excel.Application.VBE, Workbook.VBProject, VBIDE.VBE root, ProgID or global object
is introduced. Typed Import returns and the existing component.CodeModule getter
provide bounded editor chains, not complete binding of real corpus expressions.
Required arguments and read-only access feed existing checks; no rule promotion
or semantics change is part of B1. Unknown partial members do not produce new
absence-derived errors. Local Object receiver shadowing must retain late binding.

Tests distinguish unscoped corrections from scoped authority and include
reference order, typed bridge completion, required Import/Export signatures,
Count hover/read-only range, accepted named filename and partial omissions.
VBE/COM execution, complete parser acceptance, full gold/inventory/oracle,
1199-procedure cause/performance and parent completion remain unverified.

## Conservative indexed receivers

The B1 type exposed an existing shared expression-resolver fallback: an unknown
indexed result could retain the original collection type and inherit its members,
signatures, hover and argument/read-only diagnostics. This correction applies to
the same condition in any library, not just VBIDE. It does not infer an Item,
default member, element type, native return type or reference qualification.

Visible symbol roles now distinguish calls that consume their parentheses from
array indexing and shorthand default-member indexing. A declared array's element
type and a Function/Declare Function or parameterized getter's result must not
receive a second implicit default lookup. Existing known element/default metadata
is used first. If it cannot determine the result, only an explicitly collection
type with nonempty index arguments becomes unknown; legacy non-collection and
empty-parentheses fallback behavior is retained.

The interactive fragment fast path defers parenthesized roots to the document
resolver, which has the declaration role and IsArray information. Full, relative,
With/property-return and diagnostic-base paths use the same conservative result
boundary. A method or parameterized property consumes its own call arguments;
only the existing zero-argument-property rule can leave parentheses for indexing
the returned collection.

Regression controls cover 33 owned cases: direct/indexed receivers, typed arrays,
known call results, known elements/defaults, With, shadow, reference order and
NoRef. A module variable's completion-only leak through a same-named Object
parameter remains a documented pre-existing limitation; its known signatures and
diagnostics remain suppressed. Existing direct-With projection gaps,
function-return slots and complex-expression binding are not resolved or certified
here. Bounded same-fixture cost observations for the fast-path deferral are not
whole-product performance or a full-LSP convergence guarantee.

Consecutive argument groups consume one role at a time. A function call or array
subscript consumes the first group only; each later group requires existing
element/default-return evidence on the preceding result. For example, a declared
Dictionary function returns Dictionary after its call, its Item returns Variant,
and another group remains late bound rather than inheriting Dictionary members.
Known default parameters use the existing argument-count check. Strings, escaped
quotes and nested arguments use the existing matching-parenthesis routine;
unclosed groups and unexpected suffixes remain unresolved. This does not assert
named-argument mapping, argument-type compatibility, function-array returns or
complete parsing of arbitrary expressions.

Snapshotless parenthesized member completion reuses one document index in a
request-local type context. Documents with a snapshot retain the existing resolver
and snapshot cache; failed index construction retains the old fallback. No shared
cache, metadata inference or new fragment resolver is introduced. Bounded controls
compare malformed/partial procedures, same-named accessors, conditional/form
documents and symbol-provider/snapshot variants; they are not proof for every
parser-recovery state. Warm API measurements distinguish snapshot reuse from
snapshotless queries and do not establish whole-product performance.
