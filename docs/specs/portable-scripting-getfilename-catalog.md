# Scripting.GetFileName partial catalog

C1 adds only a GetFileName method to Scripting.FileSystemObject, with required
pathspec represented as Variant and String return. Existing FSO fields and
388 prior source/producer/data paths remain unchanged. New types, constants,
schema, loader/binder priority, diagnostic rules, defaults or profiles are absent.

## Evidence and conservative types

The independent [bundle](../../scripts/portable-catalog/scripting-getfilename/README.md)
retains primary ownership, syntax/part table, Remarks and NOTE. Remarks explicitly
supports String return; signature-only selection would omit that evidence.
The NOTE calls the input a provided path string, but the part table does not
declare its exact COM type. Under the existing Tier2 unspecified-type contract,
Variant is conservative metadata, not independent native VARTYPE qualification.
Do not narrow the parameter to String, infer readonly/property or default/ByRef
flags, or claim runtime file existence checks from this positive catalog.

## Applicability and acceptance

Historical unscoped same-arity curated correction/fill is intentional. Matching
scoped local return/parameter/access/summary/omission fields remain authoritative;
more expressive generated ParamArray signatures retain their prior guard.
Portable-only ignores caches. Scripting still has no new qualified exact profile;
NoRef, unknown/mismatched version/LCID/profile, broken and unrelated references
remain Incomplete. Partial catalog misses cannot authorize missing-name errors.

Owned controls protect required/named arguments and full ranges, local authority,
shadow/order and other-library same-name methods. A bounded fixed corpus-site
before/after API observation is separate from canonical project binding and gold;
four lexical sites are not four observed compile-equivalent improvements.
Offline Win/Linux generation, final-head isolated Linux CLI/stdio and new CI,
native, independent and actual review evidence keep separate source attribution.

Unknown source/license/lock/producer drift fails before either sentinel changes;
per-output atomic replacements are not a paired transaction or authentication
of deliberately changed producer/lock inputs. #1047 default-instance binding,
Open/Save/Remove discrepancies, MSXML/profile qualification, complete gold/
inventory/oracle, 1199 causality and all-stage performance remain unfinished.
