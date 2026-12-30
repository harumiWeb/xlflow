# Portable Tier 1 catalog generation

## Worksheet functions, tables and sorting

The Excel batch adds 23 member names and supplies the existing `Sort.SetRange`
method's required `Rng As Excel.Range` parameter. The 13 WorksheetFunction
methods are SumIf, CountIf, AverageIf, CountBlank, Round, RoundUp, RoundDown,
Large, Small, IfError, Rank, Trim and Clean. These entries belong to
`Excel.WorksheetFunction` only. Use the documented Arg1/Arg2/Arg3 names for
named arguments. For example, both calls below use the same signature.

```vb
total = wf.SumIf(amounts, ">0")
total = wf.SumIf(Arg1:=amounts, Arg2:=">0", Arg3:=prices)
```

The batch also covers ListObject filter visibility and row stripes, ListRow
and ListColumn deletion, AutoFilter.FilterMode, ShowAllData on Worksheet and
AutoFilter, and Sort.Header, Orientation and SortMethod. The last two use the
new XlSortOrientation and XlSortMethod groups. SetRange applies to sheet
ranges outside tables. An empty return field supplies no result type.

The pinned VBA-Docs member pages supply the individual argument rows.
The public PIA signatures provide a cross-check only. In particular, the
[SumIfs table](https://github.com/MicrosoftDocs/VBA-Docs/blob/98410e36dbec545ad507cbca370a13c1b948b881/api/Excel.WorksheetFunction.SumIfs.md)
groups arguments whose optionality differs in the
[PIA signature](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.worksheetfunction.sumifs).
SumIfs, CountIfs and AverageIfs remain outside this batch. ListRows.Add and
ListObjects.Add retain their previous entries because VBA-Docs and the
same-name PIA methods differ in arity. No passing modes, ParamArray contracts,
default values or namespace completeness are inferred.

## Range data operations

Prepare the following batch against the same pinned VBA-Docs revision and
license inputs as the method batch below.

```sh
python scripts/portable-catalog/prepare_object.py --receiver Excel.Range --readonly-property Excel.Range:CurrentRegion --method AdvancedFilter,SpecialCells --method TextToColumns,CopyFromRecordset --upstream-root /src/VBA-Docs --stage /tmp/review-range-data
```

The read-only Range return is limited to CurrentRegion. It lets a caller
filter the contiguous region around a cell and select specific cells.

```vb
Set data = anchor.CurrentRegion
data.AdvancedFilter Action:=xlFilterInPlace, Unique:=True
Set visible = data.SpecialCells(Type:=xlCellTypeVisible)
```

Cross-check the selected VBA tables with the public Excel PIA signatures for
[CurrentRegion](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.range.currentregion?view=excel-pia),
[AdvancedFilter](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.range.advancedfilter?view=excel-pia),
[SpecialCells](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.range.specialcells?view=excel-pia),
[TextToColumns](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.range.texttocolumns?view=excel-pia)
and [CopyFromRecordset](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.range.copyfromrecordset?view=excel-pia).
CopyFromRecordset returns VBA Long. Its Data parameter stays Variant.
TextToColumns has 14 optional arguments. FieldInfo and SpecialCells.Value
remain Variant, without array shape or inferred defaults. The XlCellType,
XlFilterAction, XlTextParsingType and XlTextQualifier tables add 16 constants
and preserve xlCellTypeVisible (12). SpecialCells retains its Range return.

Replace and AutoFilter differ in arity between the pinned VBA pages and
the PIA. RemoveDuplicates has no explicit VBA return section and conflicting
Columns optionality. Leave these signatures outside this batch.

## Prepare a method batch

Use a local MicrosoftDocs/VBA-Docs checkout at
`98410e36dbec545ad507cbca370a13c1b948b881`. The same stage, review, apply and
offline generation steps below apply to methods. The following example prepares
the Range batch from the preceding bundle. On a current bundle it verifies the
same records and adds zero.

```sh
python scripts/portable-catalog/prepare_object.py --receiver Excel.Range --method Copy,Cut,PasteSpecial,AutoFill,FindNext,Insert,Delete --method AutoFit,ClearFormats,ClearOutline,ClearNotes,ClearContents --upstream-root /src/VBA-Docs --stage /tmp/review-range
```

Only reviewed receiver/method pairs are eligible. Check the pinned
[Range VBA pages](https://github.com/MicrosoftDocs/VBA-Docs/tree/98410e36dbec545ad507cbca370a13c1b948b881/api)
against the [public Excel PIA Range signatures](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.range?view=excel-pia)
when extending the profiles. The PIA is a cross-check only. Selected VBA text,
numeric facts, attribution and license inputs follow the Tier 1 policy below.
The helper checks ownership, ordered syntax and table agreement, required and
optional counts, supported types and an explicit return section. Missing tables
are accepted only for reviewed zero-argument methods. Enum parameters bring
their reviewed tables into the stage. Apply reconstructs records and checks
upstream bytes before publication.

Ten methods are new. Copy keeps its optional Destination and ClearContents
keeps zero arguments, both gaining Variant returns. AutoFill requires Destination
As Excel.Range and accepts optional Type. PasteSpecial accepts four optional
arguments in order (Paste, Operation, SkipBlanks, Transpose). XlAutoFillType,
XlPasteType and XlPasteSpecialOperation contribute 28 new constants and retain
the existing xlPasteValues. Insert and Delete keep Variant shift arguments.
FindNext accepts optional After and returns Excel.Range. Find stays unchanged,
including its Variant SearchDirection. FindPrevious remains excluded because
VBA-Docs names Before and the PIA names After.

The catalog separates properties and methods. A return type supplies a
value-bearing signature. A missing return cannot distinguish an unknown result
from a Sub. ParamInfo supports ParamArray but these sources do not establish it.
No passing mode, array shape or default value is inferred. Extending these facts
requires separate evidence and consumer review. The batch changes no host
behavior, absence proof, reference gating or generated DB precedence.

## Prepare a property batch

`prepare_object.py` is a developer authoring helper, not a product provider.
It requires an already available local VBA-Docs checkout at this bundle's pinned
revision. Git object reads disable lazy fetch; there is no network fallback.
Explicit Single/Double/String/Boolean property groups are supported. `--property` declares read/write intent; `--readonly-property` declares read-only intent. Existing Single/String commands remain compatible. The helper
checks property ownership, syntax, scalar-type and read/write source statements;
it does not infer types or crawl an object index. Review VBA/PIA agreement before
applying. Ambiguous or conflicting records stop without replacing the bundle.

```powershell
python scripts/portable-catalog/prepare_object.py --receiver Excel.Shape --property Single:Left,Top,Width,Height,Rotation --property String:Name,AlternativeText,Title --upstream-root C:/sources/VBA-Docs --stage C:/temp/shape-bundle
python scripts/portable-catalog/generate.py generate --inputs C:/temp/shape-bundle --output C:/temp/reviewed-output
python scripts/portable-catalog/generate.py check --inputs C:/temp/shape-bundle --output C:/temp/reviewed-output
# After reviewing the new existing-format lock and selected input bytes:
python scripts/portable-catalog/prepare_object.py --apply --stage C:/temp/shape-bundle --upstream-root C:/sources/VBA-Docs
python scripts/portable-catalog/generate.py generate
```

Apply requires the same pinned local checkout via `--upstream-root`. It verifies
each addition's raw source digest and selected bytes before writing any additions.
A missing local blob, revision mismatch, or source mismatch stops apply without
fetching missing content or replacing the bundle.

Preparation leaves the source bundle untouched. Apply adds records only, retaining the existing record prefix
and policy. Equal preparation/application reruns are idempotent. Validation
failures preserve existing bundle and generated outputs; writes are individual
atomic replacements, not a transactional filesystem publication guarantee.

An OS write failure before lock replacement can leave unreferenced files in
`inputs/`; the old lock prevents them from adding catalog properties. After
correcting the write failure, rerun the same reviewed stage with the same pinned
`--upstream-root`: identical existing inputs are accepted and the lock can finish.
Different existing bytes are rejected and require review.

The Shape batch includes seven new properties: Left/Top/Width/Height/Rotation
as Single and AlternativeText/Title as String. Existing Name As String receives
source provenance. All are read/write, without new runtime coordinate or text
behavior. Rotation rounding remains an Excel behavior, not a new validation
rule. No new receiver or factory edge is claimed. The developer helper removes
repeated selection/hash/receiver transcription; no productivity or KPI result
has been measured. Existing CC BY documentation notices and MIT code distinction
remain unchanged. Existing partial coverage and profile authority still apply.

The Application state batch adds read/write Boolean Interactive,
AskToUpdateLinks, DisplayStatusBar, PrintCommunication and CalculateBeforeSave,
plus explicit read-only Boolean Ready, using the unchanged two-group interface.
All six are no-argument properties from the pinned VBA documentation, checked
against public PIA signatures. Returned True/False values are distinct from the
independent type and access declarations. AskToUpdateLinks=False means automatic
link updates, not disabling links or guaranteeing safety. Printer communication,
cached PageSetup commands, calculation conditions and readiness remain runtime
behavior, not new diagnostics or setter/printing guarantees. Ready is metadata
for reads; no new assignment diagnostic or receiver edge is added. The existing
standalone-access quotation follow-up remains deferred; this batch has typed
access declarations in its evidence. No helper/generator change or measured
productivity claim is included.

The Workbook state batch adds read-only String CodeName, read-only Boolean
HasPassword, HasVBProject, ProtectStructure, ProtectWindows and CreateBackup,
and read/write Boolean CheckCompatibility. All seven are no-argument properties
from the pinned VBA documentation, checked against public PIA signatures, using
the unchanged three-group interface. Type and access come from explicit
declarations, not returned True/False values or state prose. CodeName does not
add identifier binding or runtime renaming. Protection/password/project flags
are observations, not security-strength, encryption or bypass guarantees;
CreateBackup and CheckCompatibility do not add file-backend behavior or new
diagnostics. No getter/setter execution, helper/generator change or measured
productivity result is claimed. Existing partial/profile/local authority and
the deferred standalone-access quotation follow-up remain unchanged.

The Worksheet protection batch adds read-only Boolean ProtectDrawingObjects and
ProtectScenarios, and read/write Boolean EnableAutoFilter, EnableOutlining and
EnablePivotTable, using the unchanged two-group interface. All five are
no-argument properties with explicit type/access declarations in the pinned VBA
documentation and public PIA agreement. The enablement settings apply under
user-interface-only protection; runtime conditions and persistence limitations
are not new diagnostics or guaranteed setter effects. The catalog does not
protect or unprotect a sheet, assess security strength, or prove getter/setter
execution. Existing ProtectContents and AutoFilterMode remain unchanged. No
helper/generator change, new receiver edge or measured productivity claim is
included; partial/profile/local authority and the deferred standalone-access
quotation follow-up remain unchanged.

This developer tool converts a bounded, reviewed public documentation slice into
the existing embedded VBA database. Python 3.12+ is sufficient. Runtime xlflow,
ordinary Go tests, and releases consume the checked-in JSON without invoking
Python, fetching sources, or opening Office.

## Offline generation

From the repository root:

```powershell
rtk python scripts/portable-catalog/generate.py generate
rtk python scripts/portable-catalog/generate.py check
rtk python scripts/portable-catalog/test_generate.py -v
```

`generate` validates the complete input bundle and source facts in memory before
replacing either output. Each output is replaced atomically; this developer
operation is not a multi-file runtime publication protocol. Run it in the source
checkout, review both files, and commit them together. Validation failures do not
modify an earlier output. `check` regenerates in memory and compares exact bytes
without writing anything. `--inputs` and `--output` select isolated directories.

The outputs are `internal/vbadb/builtin/zz-portable-tier1.json` and
`portable-tier1-provenance.json`. The latter binds the source lock and generated
data bytes, source facts, selected profiles, omissions, and attribution. Existing
`catalog-provenance.json` remains the separate provenance of legacy curated data.

## Pinned public sources and redistribution

All actual generator inputs come from Microsoft Corporation and contributors'
[VBA-Docs](https://github.com/MicrosoftDocs/VBA-Docs) at
`98410e36dbec545ad507cbca370a13c1b948b881`.

`sources.lock.json` records each upstream path and SHA-256, its bounded selection
transform, the checked-in selected input and hash, and the reviewed projection.
The `.txt` inputs retain constant identifier/value table cells or introductions,
syntax, parameter, and return sections before remarks/examples. `reference-v1`
also retains reviewed object/property remarks needed for default/collection/RW
facts, stops before examples/See also, and rejects fenced code or HTML comments.
Generated symbol
metadata excludes explanatory prose and code examples. These selections and
transformations are modifications of the upstream documentation; no endorsement
is implied. Selected text uses LF and trims trailing whitespace. The original
license/notice terms are retained with that whitespace normalization as inputs:

- Documentation/content: [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/),
  `inputs/LICENSE.txt` and `inputs/ThirdPartyNotices.txt`.
- Upstream code license: MIT, `inputs/LICENSE-CODE.txt`. Code examples are not
  imported by this pipeline.

To reconstruct the exact bundle with network access explicitly enabled:

```powershell
rtk python scripts/portable-catalog/generate.py fetch
rtk python scripts/portable-catalog/generate.py check
```

`fetch` accepts only the reviewed repository/revision, verifies full upstream
bytes and selected bytes, and stages every download before replacing any input.
It never downloads or loads product DLLs, TypeLibs, PIA assemblies, workbooks, or
private Office-extracted metadata. A download failure leaves the prior bundle.
Input replacement itself is per-file, rather than a power-loss-safe transaction.

NetOffice and MS-VBAL were research references, not additional extracted data
sources for this slice. NetOffice wrappers/overloads are not parsed. For a source
update, review the license, upstream revision, original and selected hashes,
selection transform, ownership, and each projection before changing the lock.
Never refresh hashes merely to make a failing generator pass.

## First slice and limitations

The slice reviews 213 documented VBA constants, 97 constants in the 18 selected
Excel enum groups, seven MSForms ShowDropButtonWhen/ScrollBars enum values, and
12 member/function signatures across Range, TextBox, ComboBox, and VBA.Global.
It emits 241 additional constant spellings; 76 already-known constants retain
their legacy declaration and qualification instead of replacing those records.
The manifest records both emitted and retained source facts. Repeated equal
declarations are deduplicated by library/enum/name;
conflicting bare values across enum groups fail. Hexadecimal values normalize to
signed-Long-compatible decimal strings, and character constants retain the
database's existing escaped-string convention.

The #1058 Forms initialization slice adds ten standard control types and 90
member declarations (102 member/function signatures in total). It covers
ListBox/ComboBox list population, TextBox/ComboBox selection, focus, control
dimensions/interactivity, Controls Add/Count/Clear and UserForm Show/Hide.
ComboBox/ListBox explicitly expose their documented Value default; Controls keeps
legacy Item indexing and gains a reviewed collection/element hint. These use the
existing runtime schema; no COM interfaces or inheritance are synthesized.

Type/default/collection projections require literal evidence in pinned selected
text. Unknown hint keys, conflicting hints, missing evidence and invalid
collection/default combinations fail before publication. Generic control
properties are projected onto an explicit reviewed receiver list, not inferred
from dynamic corpus receivers. Count/ListCount and unannotated optional scalar
arguments conservatively remain Variant; their documentation does not establish
a precise COM scalar signature. Default argument values are not represented.
Ambiguous List arity, Font ownership, ReturnInteger/ReturnBoolean event wrappers,
custom helpers such as ResizeAsTarget, and Control.ListCount stay unavailable.

Receiver identity and member names are compared without case. Equal member
duplicates keep the first spelling and category; differing signatures fail even
across methods/properties. Only `methods` and `properties` are supported member
categories. Inputs for one receiver must agree on `type_kind` (omitted means
`class`) and `global_namespace` (omitted means false); a later input cannot change
the receiver's profile. The manifest hashes the exact lock bytes parsed for that
generation, rather than re-reading a potentially changed file for its identity.

At module initialization, after Python has loaded the code, the generator records
the source file hash it can observe. Generation checks that file against the
snapshot at entry and again after building outputs. A changed or unreadable file
stops generation before either previous output is replaced; provenance uses the
captured hash. This detects later checkout drift, not a replacement before the
snapshot, Python loader/cache differences, or changes after the final check. It
does not authenticate executing code or make publication transactional. Generate
and run offline `check` in a stable checkout, then review and commit both outputs.

VBA documentation table titles are not enum declarations. Their constants do not
invent enum types or enum-qualified spellings. Excel enum names and MSForms
settings use their explicitly reviewed enum identities. Existing types, aliases,
other signatures remain in the legacy data. Explicit reviewed Forms
default/collection hints extend those legacy positives without proving absence.

`Range.Value` gains its optional `RangeValueDataType` parameter; `Range.Find`
retains its reviewed optional parameters/return. `Range.Row`/`Column` retain
read-only Long metadata. The TextBox properties and ComboBox drop-button property
are semantic member knowledge, not a claim that FormSpec can persist those fields.

The Workbooks.Open documentation marks FileName Optional/Variant, while the
existing curated declaration requires Filename/String. This input is retained
with an explicit `retain-legacy` disposition rather than silently changing
argument validation without VBE evidence. Len's alternative string/varname syntax
uses the existing single Expression/Variant parameter. `vbNewLine` remains
platform-dependent, and a null BSTR (`vbNullString`) is not reinterpreted as a
literal empty string; both retain existing metadata.

The fixture-derived selection profiles remain VBA 4.2, Excel 1.9, and MSForms 2.0,
LCID 0. They are bounded fallback profiles, not a mapping from documentation dates
to every Office version, or a complete saved/live project reference inventory.
Unknown or different profiles remain incomplete. No references are added to a
project merely because these symbols are embedded.

All generated types keep `source=xlflow` and `confidence=curated`. Generating JSON
from documentation does not establish `typelib/generated` member confidence,
namespace coverage, exhaustive value-name guards, VBE compilation, or runtime
behavior. The existing Resolved/Absent/Incomplete contract and reference priority
apply. A partial miss, including `fmShowDropButtonAlways`, remains Incomplete.

Tier 2 Office/Scripting shipped separately; remaining Tier 3 VBIDE/ADODB/MSXML
source/applicability work belongs to follow-up #1045.
The semantic corpus collector/gold ledger belongs to #1044; lexical catalog hit
counts are not a substitute for its scoped semantic and FP/FN measurements.

## Verification

The table-ten batch adds Count on ListObjects/ListColumns/ListRows (curated Long
correction described below), ListObject DisplayName/ShowHeaders/ShowTotals, ListColumn Name/Index,
ListRow Index, and ListColumns.Add. Add returns ListColumn and takes Optional
Position As Variant, without a fabricated default value or passing mode.
Getter-only wording does not establish read-only access. Existing ListRows.Add
and Item/default/element contracts are unchanged. These ten signatures remain
partial positives, without runtime table-shape or namespace completeness claims.

The three Count source documents say **Integer**; their immutable selected text
and hashes are retained. The reviewed signature profiles explicitly correct the
return type to **Long**, rather than asserting that upstream documents Long.
The existing lock `limits` and generated provenance retain this discrepancy and
the bounded observation: Excel 16.0 build 17932 / VBA64 assigned each Count to a
VBA Variant and reported VarType 3 / TypeName Long (ListRows 1 and 32769,
ListColumns 1 and 2, ListObjects 1 and 2). Integer/Long controls reported 2/3.
The first probe stopped before execution because a new module already contained
Option Explicit; after checking/removing only that owned boilerplate, full source
and procedure identity matched before execution and owned cleanup was confirmed.
The Microsoft PIA [ListRows](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.listrows.count?view=excel-pia),
[ListColumns](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.listcolumns.count?view=excel-pia)
and [ListObjects](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.listobjects.count?view=excel-pia)
Count pages independently document Int32. PIA host types alone are not VBA
subtype measurements. This correction does not prove native TypeLib declarations,
ByRef compilation, every Office version or namespace completeness. No Office
binary/TypeLib metadata is redistributed or loaded by generation/runtime.

The Excel object batch adds reviewed properties and methods across Application,
Workbook, Worksheet, Range, Workbooks and Worksheets through the same offline
generator and pinned documentation revision. Formula/NumberFormat remain Variant;
HasFormula retains its documented nullable Variant and read-only flag. Workbooks
Add retains the optional Template and Workbook return. Legacy collection Item
defaults and Worksheets Add remain unchanged where the selected documentation
does not establish the existing precise contract. StatusBar (String versus False)
and SaveAs (return contract not established) are omitted. Getter descriptions
without explicit access wording do not acquire read-only assertions. This is a
partial-positive batch, not complete object/namespace or VBE coverage.

Run offline generation twice on Windows and Linux and compare both output hashes.
Tests cover missing/tampered inputs and licenses, unsupported numeric/parameter
syntax, conflicting/equal duplicates, ownership, alias/completeness rejection,
and failures preserving existing outputs. The Go documentation-catalog tests
bind the output digest, protect legacy values, exercise new portable positives,
unsupported versions/partial misses, and existing editor completion/hover/signature
consumers. Existing scoped TypeDB tests protect generated/reference priority.

```powershell
rtk powershell -NoProfile -ExecutionPolicy Bypass -File scripts/dev/go.ps1 test ./internal/vbadb ./internal/typedb ./internal/semanticrefs -count=1
```

## Names creation and visibility

Parameter-table headers are recognized by their four-column structure and
Required/Optional and data-type headings, so the actual Optional Variant
argument named Name is retained. Malformed data rows still fail validation.

Names.Add now includes all eleven documented Optional Variant arguments, in
source order, retaining its Excel.Name return. Name.Visible adds a read/write
Boolean property. These are one completed callable signature and one new
property, not new receiver types or complete Names coverage.

The pinned VBA-Docs and public PIA descriptions agree on these types and
optionality. Conditional Name/NameLocal and RefersTo requirements, Nothing on
missing references, Visible=True and MacroType=3 descriptions remain limits,
not new validation, literal defaults, passing modes or non-null guarantees.
Names.Item/default/element and existing Count Long corrections stay unchanged.
RefersToR1C1 property expansion is omitted because VBA String and PIA Object
descriptions differ. No runtime or all-Office-version proof is implied.

## AddShape factory

Shapes.AddShape adds five required arguments: Type As Office.MsoAutoShapeType,
then Left, Top, Width and Height As Single, returning Excel.Shape. The exact
qualified enum spelling is retained from pinned VBA documentation and public
PIA corroboration; arbitrary Office parameter types remain rejected.

This adds one method/factory edge, not new receiver types or enum constants.
The existing 184 MsoAutoShapeType constants remain Office-reference scoped.
No enum TypeInfo declaration, value-range diagnostic, passing mode, default,
coordinate validation, non-null or actual Excel creation guarantee is added.
Displaying the parameter type is distinct from resolving an enum declaration.
The existing DB loader already synthesizes curated enum types from scoped
enum-group constants; that pre-existing Office type resolution is unchanged.

## PageSetup print-report batch

Six source-backed String read/write properties cover PrintArea (existing), PrintTitleRows, PrintTitleColumns, CenterHeader, RightHeader and CenterFooter (five new properties). The existing Worksheet.PageSetup receiver edge is reused. LeftHeader/LeftFooter lack explicit scalar type in the pinned VBA source; RightFooter has contradictory descriptive text and remains excluded. These facts do not establish printing behavior or setter coercion. Reuse the object helper with `--receiver Excel.PageSetup --property String:PrintArea,PrintTitleRows,PrintTitleColumns,CenterHeader,RightHeader,CenterFooter` and the same pinned local upstream for prepare and apply.

## PageSetup layout batch

Use `--receiver Excel.PageSetup --property Boolean:CenterHorizontally,CenterVertically,PrintGridlines,PrintHeadings,BlackAndWhite,Draft`
with the same pinned local upstream and stage workflow above. All six are new
no-argument read/write Boolean properties, with explicit type/access declarations
in pinned VBA documentation and public PIA agreement. Returned True/False values
do not establish the independent type/access facts. The existing Worksheet.PageSetup
edge is reused; no receiver/factory edge or helper/generator change is added.
PrintGridlines and PrintHeadings apply to worksheets; PrintHeadings concerns
printing rather than the Window.DisplayHeadings screen setting. Draft describes
omitting graphics, without a measured printing-performance claim. These metadata
facts do not execute printing or guarantee printer/UI behavior, setter effects
or persistence. Existing String properties and Variant Orientation/Zoom/Fit
metadata, partial/profile/local authority and the deferred standalone-access
quotation follow-up remain unchanged. Batch authoring reuse has no measured KPI.

## Workbook shared-state and change-history batch

Use `--receiver Excel.Workbook --property Boolean:KeepChangeHistory,HighlightChangesOnScreen,ListChangesOnNewSheet,ShowConflictHistory --readonly-property Boolean:MultiUserEditing`
with the same pinned local upstream and stage workflow above. The five new
no-argument Boolean properties have explicit fixed VBA access declarations and
public PIA agreement: MultiUserEditing is read-only, and the other four are
read/write. Existing Workbook and Application.ActiveWorkbook receivers are reused.
These are shared-workbook/shared-list contracts, not general modern coauthoring.
The source says ShowConflictHistory fails unless the workbook is open as a shared
list and names MultiUserEditing as the state check. This batch does not add runtime
validation, sharing, history generation or conflict resolution. Other methods and
duration settings from source examples are excluded; examples are not imported.
The RO flag enables existing VB034 for matching references and resolvable typed
assignments; no new diagnostic code is added. Hover/completion observations do not
measure assignment runtime or actual getter/setter execution. UI, restore,
persistence and security effects remain unverified. Helper/generator, earlier
batches, default/partial/profile/local authority and the optional quotation defer
remain unchanged; productivity/KPI gains are unmeasured.

## Workbook calculation and link settings batch

Use `--receiver Excel.Workbook --property Boolean:Date1904,PrecisionAsDisplayed,ForceFullCalculation,UpdateRemoteReferences,SaveLinkValues`
with the same pinned local upstream and stage workflow above. All five are new
no-argument read/write Boolean properties, with fixed VBA source and public PIA
agreement. ForceFullCalculation has explicit intro access and a separate Boolean
Return value; returned True/False values do not establish a declaration type.
Its documented effect lasts until Excel is restarted, without a new calculation
or performance guarantee. Date1904 and PrecisionAsDisplayed describe calculation
settings, not verified conversion or precision effects. UpdateRemoteReferences
describes DDE/OLE link updates, not comprehensive link disabling or security;
SaveLinkValues does not establish verified persistence. No default value, new
diagnostic, receiver/factory edge or helper/generator change is added. Existing
partial/profile/local authority, earlier batches and the deferred optional
standalone-access quotation follow-up remain unchanged. FullCalculationOnLoad
is excluded because its source path is unavailable at the pinned revision.
Object-batch authoring reuse has no measured productivity or KPI result.

## Application editing and input batch

Use `--receiver Excel.Application --property Boolean:EditDirectlyInCell,CellDragAndDrop,MoveAfterReturn,ExtendList,FixedDecimal,EnableAutoComplete`
with the same pinned local upstream and stage workflow above. All six are new
no-argument read/write Boolean properties, with independent explicit type/access
declarations and public PIA agreement. Returned True/False values do not establish
a declaration type. Existing Application and Workbook.Application receivers are
reused, with no new receiver/factory edge or helper/generator change.
These properties describe Excel editing/input flags; portable metadata does not
implement the UI or verify getter/setter, restore or persistence effects.
MoveAfterReturnDirection and FixedDecimalPlaces are separate properties that
are not added, and directions, decimal places and defaults are not inferred.
ExtendList's documented input-pattern conditions are not new diagnostics or
runtime validation. Ready retains its existing read-only metadata. Previous
batches, partial/profile/local authority and the deferred standalone-access
quotation follow-up remain unchanged. Batch authoring reuse has no measured
productivity or KPI result.

## Application display/input hints batch

Use `--receiver Excel.Application --property Boolean:DisplayFormulaBar,DisplayScrollBars,ShowToolTips,DisplayFunctionToolTips`
with the same pinned local upstream and stage workflow above. The four new
no-argument Boolean read/write properties have explicit fixed VBA declarations
and public PIA agreement. Existing Application and Workbook.Application receivers
are reused without new edges. DisplayScrollBars describes all workbooks;
ShowWindowsInTaskbar stays excluded because its fixed VBA source was unavailable.
Portable metadata does not implement Excel UI, observe host settings, or guarantee
getter/setter, restore, persistence or security effects. Existing read-only flags
can enable existing VB034 for matching references and resolvable typed assignments;
this batch adds no read-only flag or diagnostic code. Hover/completion observations
do not measure assignment execution. Helper/generator, earlier batches and
default/partial/profile/local authority remain unchanged. The optional quotation
follow-up remains deferred; productivity/KPI gains are unmeasured.

## Application path settings batch

Use `--receiver Excel.Application --property String:DefaultFilePath,AltStartupPath --readonly-property String:StartupPath,TemplatesPath,LibraryPath`
with the same pinned local upstream and stage workflow above. All five are new
no-argument String properties with explicit read/write or read-only declarations
in fixed VBA documentation and public PIA agreement. Existing Application and
Workbook.Application receivers are reused. Application.Path remains excluded:
its pinned VBA introduction lacks explicit access, and PIA getter-only does not
establish source read-only intent. No PathSeparator or new receiver edge is added.
Portable metadata does not obtain host directories, map paths to Linux, verify
values/existence/access, or perform filesystem operations. For matching references and resolvable typed receivers, the read-only flags
enable the existing VB034 read-only assignment diagnostic for StartupPath,
TemplatesPath and LibraryPath. No new diagnostic code is added. This is the
existing source contract, not an executed assignment probe; actual getter/setter,
restore, persistence and security effects are unverified. Helper/generator, prior batches and default,
partial/profile/local authority remain unchanged. The optional standalone-access
quotation follow-up stays deferred; batch reuse has no measured productivity/KPI.

## Worksheet state batch

Use `--receiver Excel.Worksheet --property String:ScrollArea --property Boolean:AutoFilterMode,EnableCalculation,DisplayPageBreaks --readonly-property Boolean:FilterMode` with the same pinned local upstream and stage workflow above. All five properties are new; no receiver edge is added. Prepare and apply validate explicit source type/access against the requested intent. FilterMode is getter-only; this does not add a setter diagnostic. AutoFilterMode can be set to False but not True, DisplayPageBreaks requires a printer for setting, and EnableCalculation has recalculation side effects described by the original documentation. These are documentation limits, not new runtime guarantees or validation rules. Variant/Object/enums and parameterized properties remain outside the object helper.

## PageSetup margins and limited Double authoring

Use `--receiver Excel.PageSetup --property Double:LeftMargin,RightMargin,TopMargin,BottomMargin,HeaderMargin,FooterMargin`
with the pinned local upstream and prepare/review/generate/check/apply workflow
above. All six new properties are no-argument read/write Double values, with
explicit ownership, type and access in fixed VBA documentation and public PIA
agreement. Worksheet.PageSetup is the existing receiver edge; no edge is added.
The values are documented in points. This metadata does not execute printing,
convert units, observe host values or guarantee getter/setter, restore,
persistence or security effects.

The helper adds Double to four explicit type gates, including Return value
evidence and canonical apply revalidation. There is no coercion from Single,
Variant, String or Boolean, no other numeric-type expansion, and no new type
framework. Generic declaration-conflict detection, strict positive read-only
proof, conservative read/write conflict rejection and Boolean-literal handling
remain unchanged. Generator code/hash/version, schema and providers are unchanged;
the helper alone does not change lock/data/provenance. The six reviewed inputs
intentionally update those artifacts through the existing generator.

Existing String/Boolean and Variant Orientation/Zoom/Fit policies and
default/partial/profile/local authority remain unchanged. Existing RO metadata
can enable VB034 on matching references and resolvable typed assignments; no new
diagnostic code is added. Hover/completion evidence does not measure assignment
runtime. The optional standalone-access quotation follow-up remains deferred.
Authoring reuse has no measured productivity or KPI result.

## Application geometry and usable-area batch

Use `--receiver Excel.Application --property Double:Left,Top,Width,Height --readonly-property Double:UsableWidth,UsableHeight`
with the same pinned local upstream and prepare/review/generate/check/apply
workflow above. These six new no-argument Double properties use the unchanged
two-group helper: Left/Top/Width/Height have explicit Returns-or-sets declarations,
and UsableWidth/UsableHeight have explicit Read-only Double declarations. Public
PIA signatures agree. Existing Application and Workbook.Application receivers
are reused; no receiver/factory edge is added.

Values are in points. Left/Top locate the main application window relative to
the screen; Width/Height describe its dimensions. UsableWidth/UsableHeight are
the maximum space a window can occupy in the application window area, not a
general pixel-resolution or current-screen-value contract. Runtime restrictions
remain explicit: Width is read-only when minimized and returns icon width;
Height is read-only/icon height when minimized and cannot be set when maximized;
Top controls icon position when minimized. General RW metadata does not promise
unconditional setting. WindowState enums, defaults, state diagnostics and runtime
validation are outside this batch.

Portable metadata supports editing these VBA expressions on Linux; it does not
implement Excel UI or observe host values. The two RO flags can enable existing
VB034 for matching references and resolvable typed assignments; no new diagnostic
code is added. Hover/completion does not measure assignment runtime or actual
getter/setter effects. Restore, persistence and security remain unverified.
Helper/generator/Python tests, earlier batches and default/partial/profile/local
authority remain unchanged; the optional quotation follow-up stays deferred.
Authoring reuse has no measured productivity or KPI result.
