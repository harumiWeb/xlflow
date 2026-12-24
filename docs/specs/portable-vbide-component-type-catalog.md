# VBComponent.Type partial catalog

B2 adds only Type, a no-argument read-only property on the existing
VBIDE.VBComponent, and five Long constants in VBIDE.vbext_ComponentType.
The existing enum_group loader creates the enum type. Existing Name, CodeModule,
Export and all prior type/member fields remain unchanged.

## Source and projection

The independent [bundle](../../scripts/portable-catalog/vbide-component-type/README.md)
pins the primary VBA-Docs Type section, inherited NetOffice getter and enum,
plus four original license/notice texts. The primary section's four object
tables are validated separately. Only VBComponent's StdModule=1, ClassModule=2,
MSForm=3, ActiveXDesigner=11 and Document=100 are projected. Window, Reference
and VBProject values are explicitly excluded. Unknown roles or syntax fail
before either output changes. Per-file atomic publication is not a paired
transaction; producer snapshot and source-authentication limits remain explicit.

## Applicability

Historical unscoped curated correction/fill is intentional, including Type
return/access/summary changes to same-arity generated members. No new priority
rule is introduced. Compatibility-map and candidate constant accessors retain
their distinct collision behavior. Scoped matching local Object/Long/String
returns, writable/read-only flags, summaries, value300 and missing facts remain
authoritative. Portable-only ignores generated caches.

NoRef, unknown or mismatched profile/version/LCID, broken and unrelated
references gain no Type/enum/constant facts and remain Incomplete. Missing partial
metadata is not absence evidence. Batch and standalone lint use the existing
scoped adapter. Reference order, qualified/unqualified lookup and local shadowing
retain their existing contracts.

## Acceptance and exclusions

Owned fixtures cover direct typed VBComponent and B1 Import return completion,
hover and read-only diagnostics with full ranges, another library's Type,
scope/local authority, literal/constant checks and portable-cache behavior.
Existing 360 producer/data/input paths and old strict guards remain unchanged.
Twice-per-OS offline generation and exact-head isolated Linux CLI/stdio are
separate evidence from pre-product prototypes or pre-pause observations.

No collection Item/default/element/enumerator, upstream Excel.VBE inference,
profile/LCID guess, loader/binder/schema change or diagnostic policy is added.
Three corpus source sites/four spellings are late-bound ForEach candidates,
not measured real-code binding gains. Remove/Open/Save discrepancies, MSXML,
complete gold/inventory/native-VBE oracle, 1199 causality and whole-product
performance remain unfinished. No VBE compilation is implied by metadata tests.
