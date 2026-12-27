# MS-OFORMS persistence and projection contract

This document defines xlflow's internal, pure-Go persistence contract for
Microsoft Forms designer state stored in `vbaProject.bin`. The architectural rationale
for file-level VBA project handling remains in ADR-0012. The user-facing
UserForm schema remains the `xlflow.userform` `FormSpec`; the model described
here is a separate binary persistence model.

## Scope and entry point

`internal/vba/userforms/oforms.ReadForm` reads one top-level UserForm storage
from an already-open `internal/pack/cfb.Container`. Callers supply the storage
path and the VBA project's `PROJECTCODEPAGE`. The reader does not use Excel,
COM, VBIDE, or Windows APIs and does not silently fall back to an Excel-backed
path.

The reader owns the following structures:

- the top-level and nested `f` and `o` streams;
- `FormControl`, `FormSiteData`, `SiteDepthsAndTypes`, and
  `OleSiteConcreteControl` records;
- property masks, aligned DataBlock and ExtraDataBlock fields, StreamData,
  `TextProps`, geometry, names, IDs, and object-stream extents;
- `\x03VBFrame`, `\x01CompObj`, optional `x` streams, CFB storage metadata,
  and nested container storages;
- raw strings, padding, pictures, arrays, record tails, and streams required by
  the lossless serializer and later controlled mutation stages.

`DiscoverForms` reports root-level non-`VBA` storages containing an `f` stream.
Module classification remains the responsibility of the VBA project layer.
`SerializeForm` re-emits one model accepted by `ReadForm` as a validated set of
full-path streams and storage metadata. It performs no Excel, COM, or VBIDE
fallback.

## Explicit exported FRX reader

`oforms.ReadExportedFRX` is a separate read-only API for an explicitly supplied
LB-v8 exported object whose `f`, `o`, and `\x01CompObj` streams are at the CFB
root. It does not add fallback to `ReadForm`: that API still requires a nonempty,
named storage and its original `\x03VBFrame` stream. Exported-root mode rejects
a root `\x03VBFrame` rather than guessing between the two formats.

The caller supplies the original exported `.frm` bytes, full `.frx` bytes,
their exact SHA-256 pins, component, canonical relative FRX reference path,
expected hexadecimal `OleObjectBlob` offset, and decoding codepage. The root
and `Attribute VB_Name` must identify that component, and the blob reference
must be a direct property of the root Designer. The header scanner balances
object and property blocks, distinguishes comments and quoted strings, and
rejects missing, duplicate or malformed root references. A child's declaration
cannot supply the root reference. This does not validate source-language VBA
semantics after the Designer header. The API opens no filesystem path and
does not associate documents by basename. The selected LB header bounds the
embedded CFB; a nonzero object offset and the embedded CFB offset are recorded
separately. Designer input is capped at 1 MiB and FRX input at 64 MiB, in addition
to the shared parser's stream, record, site-count and nesting limits.

The shared parser validates complete site/object-stream boundaries and nested
storage ownership. The result retains detached raw records, levels, controls,
and a containment list. A containment row is typed only when the corresponding
known record or container level was actually decoded; a named class index with
opaque bytes is `unknown`, not a typed positive. Duplicate control names are
rejected. The only anonymous exception is the internal TabStrip already bound
and validated by its parent MultiPage's persistence records and `x` stream.
That record remains in raw controls and containment with its site ID and named
parent, but is not inserted into the named-control namespace. Other empty names
and unvalidated anonymous controls remain errors. No input or result format is
added for this exception. `OwnerComponent` and `ParentControl` describe serialized containment,
not authenticated producer ownership or source-language binding.

`Binding` records both input digests, reference path, component, object/CFB
offsets and size, codepage and optional caller-supplied `SourceRevision`.
An empty revision remains unknown; a supplied revision is not checked against
Git or a project. Codepage authority is `caller-supplied-unverified`, and
ownership authority is `serialized-containment-only`. Neither hashes nor a
successful decode authenticate a project, license, codepage or code/Designer
pair. Returned values own their persistence copies and hold no file, parser
lease or host resource; their lifetime is ordinary caller-owned Go memory.
This result is not a `Form` for `SerializeForm`, and no exported-FRX writer is
provided.

This API reads persistence only. It does not validate VBA conditional-source
semantics, relax the existing positive-view conditional-source rejection, or
create the separate owned `.bas`/Designer `.frm` pair required by B1. It does
not invoke B1 queries, modify semantic rows, grant diagnostic/absence authority,
or recover a complete project reference inventory. Native tests use synthetic
root-format data derived from existing OFORMS fixtures; the registered licensed
real-project bytes remain separate from those tests.

## Lossless binary model

Template pack and file push can explicitly request `--preserve-designer` for
code-only updates. `CompileTemplateCodeOnly` runs the normal authoring validation
and compilation, suppresses equal-caption VBFrame repair, and compares every
serialized Designer stream and storage metadata entry against the template.
Any actual Designer change fails before publication; changes are never silently
discarded. New UserForms and source-owned UserForm topology are rejected.
Normal authoring retains the existing explicit Caption synchronization contract.

Decoded values never replace their persistence bytes. Strings retain their
compression flag and original encoded bytes. Records retain masks, alignment
padding, opaque pictures and arrays, raw tails, and the complete source record.
Each container level retains its original streams and storage metadata.
Known Designer stream identities follow MS-CFB case-insensitive name matching;
the model also retains and replays the directory entry's original spelling.
Case variants such as `F`, `X`, or `\x01COMPOBJ` therefore remain byte-for-byte
present instead of being normalized or dropped.

The first known property tables cover the built-in classes represented by the
existing FormSpec contract: Label, TextBox, ComboBox, ListBox, CommandButton,
CheckBox, OptionButton, and Frame. The shared reader also recognizes Image,
MorphData, SpinButton, TabStrip, ToggleButton, ScrollBar, Form/Page, and
MultiPage cache indices so their structural boundaries and container ownership
can be validated.

An unsupported class remains an opaque control only when its site record and
`ObjectStreamSize` unambiguously delimit all of its bytes. Unknown fields
inside a known record are accepted only when its declared record boundary still
reconciles exactly; otherwise parsing fails.

The serializer is deliberately no-op and lossless. It replays the
retained `f`, `o`, optional `x`, `\x01CompObj`, `\x03VBFrame`, opaque streams,
and nested storage metadata. It then reparses that subtree with the supplied
project code page before returning it. The decoded and raw model is bound to
its read-time persistence signature; changing either side returns
`ErrUnsupportedMutation` rather than silently discarding an edit. Controlled
property compilation uses the explicit mutation boundary below; new Designer
generation remains a separate stage.

`vbaproject.Project.Forms` owns parsed Designer subtrees. Their streams and
storage metadata are excluded from generic `RawStreams` and
`StorageMetadata`, then restored by `vbaproject.Write` through `SerializeForm`.
Unrelated root streams remain opaque pass-through data. Projection is owned by the separate
`internal/vba/userforms/projection` adapter so the lossless model does not
depend on the user-facing schema.

## Encoding and geometry

The string storage contract follows [MS-OFORMS Strings](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/83c93081-0417-4f51-8e2d-9247af5003fa)
and [String Compression](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/b9d3da32-3d53-4f98-b0cb-c64af7f13457).

Compressed MS-OFORMS strings store the low byte of UTF-16 code units whose
high byte is zero; they do not use the VBA project code page. Japanese and
other characters outside U+0000..U+00FF require uncompressed little-endian
UTF-16. An odd uncompressed byte count fails. `\x03VBFrame` uses the VBA
project code page; unsupported code pages and undecodable bytes fail. CompObj identity
strings use the same supplied project code page while their complete bytes are
also retained.

Control positions and sizes remain signed HIMETRIC integers in the binary
model. Conversion to FormSpec points belongs to the projection layer.

## FormSpec projection

`projection.Project` converts one parsed `oforms.Form` to the canonical
`internal/vba/userforms/spec.FormSpec`. The result uses schema version 1,
`kind: xlflow.userform`, `basis: designer`, and parent-relative point
coordinates. HIMETRIC geometry is converted with `points = value * 72 / 2540`.

Controls are flattened in persisted preorder. IDs use deterministic
`control_NNN` values, `parentId` points at the containing control, and `zIndex`
is the persisted sibling index. Known MSForms classes receive their canonical
type and ProgID. Caption, text/value, size, position, tab index, ComboBox/ListBox
selected index, enabled state, and visible state are projected when their binary
meaning is known. File-format defaults are applied when the relevant MS-OFORMS property
record is omitted.

The root `DisplayedSize` is exposed as canonical `form.width` and
`form.height`, in points. It is the source of truth for snapshots, file pull,
and preview authoring. These fields represent the persisted display area and
can differ from Excel VBIDE's outer Designer width/height. Captured values
under `form.observed` remain snapshot-only and never override these authoring
fields. Control geometry is compared directly. Boolean control values are normalized from persisted
`1`/`0` spellings to Excel snapshot `True`/`False` spellings.

The Excel inspection path saves a private workbook copy with `SaveCopyAs`, then
reads MS-OFORMS `DisplayedSize` from the persisted UserForm and places it in the
inspection `client_width` / `client_height` fields. Those names are transport
fields; they are not sourced from VBFrame
`ClientWidth` / `ClientHeight`. Snapshot projection copies persisted
`DisplayedSize` into canonical `form.width` / `form.height`; observed fields
are not a compiler fallback. VBFrame client properties are compiler-maintained
companion values and do not seed root dimensions. Excel import/export can
normalize `DisplayedSize`, so snapshots record the actual persisted size and
do not guarantee exact equality with authored points. This behavior is
separate from pure-Go nearest-integer HIMETRIC conversion and rounding.

TabStrip is structurally recognized by the binary reader, but its persisted
`ListIndex` is not part of the current FormSpec control contract. Projection
therefore records it as unsupported rather than emitting a snapshot the
canonical loader would reject.

Binary masks, padding, TextProps, class tables, opaque tails, stream extents,
and internal site IDs never enter FormSpec. Semantically meaningful state that
has no supported FormSpec field is listed in a control's sorted `unsupported`
array and summarized by one `unsupported_properties` warning per control.
Non-empty persisted Caption values on controls without caption support are
reported as unsupported `caption`; empty cached Caption defaults are omitted
without a warning.
Non-empty site strings without a FormSpec field—including `Tag`,
`ControlTipText`, `RuntimeLicKey`, `ControlSource`, and `RowSource`—are named in
that list rather than silently discarded. Site `Name` is already represented
by the control's canonical `name` field.
Unmodeled `BooleanProperties`, control flag bits outside the projected
`Enabled` bit, and site flags that differ from the persisted default are also
reported. Supported level-specific fonts project to the typed `font` field.
Unmodeled or opaque font state, container pictures, mouse icons and extra
streams remain attached to the owning control's unsupported list and warning.
Form-level unsupported state is summarized by a form warning. Raw persistence
details used only for lossless replay are not exposed as property-bag values.
The file-pull publisher additionally appends the operational warning
`compatibility_artifact_unsynchronized` to every emitted FormSpec. It records
that pure-Go pull did not regenerate compatibility `.frm` / `.frx` artifacts;
it is not a projection-loss warning. Canonical FormSpec plus sidecar code is
valid authority for pure-Go file push, which ignores stale compatibility
artifacts. `FRM201` still rejects the marker when `.frm` code or compatibility
artifacts are selected as import authority.

For the built-in Image control, supported BMP/JPEG picture assets are exposed
by the canonical `picture` field and embedded in the Designer by the shared
pure-Go compiler. Container-level pictures and other non-Image picture
properties remain unsupported and are retained only as raw Designer data.
File-pull extraction and picture limits are defined in
[`userform-picture-assets.md`](userform-picture-assets.md).

A structurally bounded control whose type or ProgID cannot be recovered is
retained as `type: Control` with `unsupported: [controlType]`. `UFV015` accepts
that shape only as a snapshot-only placeholder. `form build` and `form apply`
reject it with `UFV006` before opening Excel; callers must replace it with a
supported type or the real custom ProgID before authoring.

## Controlled FormSpec mutation (Issue #882)

`internal/vba/userforms/compiler.CompileEdits(base, before, after, codePage)`
accepts two complete snapshots of one existing form. It applies only changed
authoring fields and returns an independently owned, reparsed `oforms.Form`
that the existing `SerializeForm` and `vbaproject.Write` can publish. It does
not consume `.frx`, open Excel, or enable Designer edits in the `pack` CLI;
CLI integration remains Issue #887.

The complete `before` snapshot must describe the existing binary topology.
Control IDs are snapshot-local parent references; exact, case-sensitive names
connect controls to retained persistence across snapshots, with type labels
matched case-insensitively. The complete `after` snapshot supplies the desired
topology. A same-name, same-type control retains its persisted payload; an
absent name is deleted, a new name is generated, and a same-name type change
replaces the control. A name change is therefore a deletion plus an addition,
not an in-place rename. Names must be unique case-insensitively across the
form. An explicitly supplied ProgID for a retained control must match its
persisted identity. Reparenting and sibling reordering are supported within the
Frame and common-control topology boundary described below. Snapshot-only `observed`,
`warnings`, and `unsupported` metadata is not mutation input. The before value
of every changed authoring field must agree with the binary model when that
value is supplied; a stale baseline fails instead of overwriting a different
persisted value.
Geometry comparisons allow the existing 0.05-point Designer parity tolerance
for Excel twip versus persisted HIMETRIC rounding.
Both snapshots must use an omitted coordinateSystem, `points`, or
`parent-relative`; all three describe point-valued geometry relative to the
owning parent. Other coordinate systems are invalid even for a no-op and are
rejected before numeric conversion, not silently interpreted as points.

The initial editable classes are Label, TextBox, ComboBox, ListBox,
CommandButton, CheckBox, OptionButton, and existing Frame containers. Their
applicable caption, text/value, parent-relative position, size, tab order,
enabled, and visible fields use explicit persistence mappings. Existing nested
control geometry remains parent-relative. Form caption and persisted root
client dimensions are supported through the same compiler mappings.
MultiPage/Page/TabStrip editing is
described in the Issue #885 contract below; Frame/common-control topology is
described separately.

For the Excel-authored unbound ComboBox/ListBox fixtures, Designer AddItem
items and ListIndex disappear after save/close/reopen. ComboBox Value persists,
but ListBox Value returns to null without persisted list state. Therefore
list/selectedIndex edits and ListBox text/value edits are rejected. RowSource
and runtime list initialization are outside this compiler's supported layouts.
The observation is retained under the compiler's Excel-authored testdata.

TextBox text and value address the same persisted Value string. A change to
one alias is sufficient; conflicting changes to both aliases fail. The same
rule applies to top-level control fields and their property-bag aliases.
Form metadata has one direct authoring path: `form.caption`, `form.width`, and
`form.height`. The `form.build` object and its aliases are invalid; observed
metadata is never synthesized into authoring intent or a supplied baseline.
Empty strings, zero, and false are explicit values. Removing a property to
request a default reset is unsupported.

The supported property bag is case-insensitive and rejects duplicate aliases.
It includes applicable common-field aliases plus Tag, ControlTipText,
GroupName (OptionButton), BackColor, ForeColor, BorderColor, BorderStyle, and
MaxLength (TextBox/ComboBox). A binary property must actually exist in the
control's persistence table. Unsupported property bags remain opaque when
unchanged; changing an unsupported property is an error. Colors use unsigned
32-bit OLE_COLOR values, BorderStyle is 0 or 1, and MaxLength is a non-negative
signed-32-bit value. Geometry uses nearest-integer HIMETRIC conversion; width
and height are non-negative and all geometry must fit signed 32-bit storage.
TabIndex is 0..32767. CheckBox/OptionButton checked values accept Boolean,
True/False, or 0/1/-1 spellings; tri-state null edits are not supported.

Compilation errors include a stable code, form, control, property path, and
reason. Codes distinguish `userform_edit_unsupported`,
`userform_edit_invalid`, `userform_edit_stale_input`, and
`userform_edit_conflict`. Any rejected edit fails the entire compilation.
No input model or snapshot is changed, and no partial output model is returned.

The low-level `oforms.ApplyEdits` boundary validates the original read-time
signature, owns a private clone, and encodes only changed records/sites.
Masks, string byte lengths, alignment, record lengths, ObjectStreamSize, and
site-data CountOfBytes are recalculated. Untouched records, TextProps, images,
opaque tails, class/depth tables, auxiliary streams, stream-name spelling, and
storage metadata are retained. MS-OFORMS strings keep their existing encoding
when it can represent the new text losslessly and can use UTF-16 otherwise.
Unknown layouts whose mutation cannot be justified are rejected. Reparse and
edited-value comparison complete before a signed model is returned; the
ordinary serializer never blesses arbitrary caller changes.

Enabled uses VariousPropertyBits bit `0x2` for embedded controls and
BooleanProperties bit `0x4` for Frame. Omitted VariousPropertyBits uses the
MS-OFORMS class-specific default, independently of flags Excel explicitly
stores for a new control. Every other flag bit is preserved. The committed
baseline/all-disabled fixtures bind these changes to saved/reopened Excel
Designer state, including nested TextBox and Frame.

## New Designer generation (Issue #883)

`compiler.CompileNew(spec, codePage)` authors a new Designer without a
template, `.frm`, `.frx`, Excel, COM, or VBIDE. `oforms.NewForm` accepts a
separate persistence-unit definition and reuses the existing property tables,
record encoders and CFB writer. It emits required `f`, `o`, `\x01CompObj`, and
`\x03VBFrame` streams, then reparses them before returning a signed model.
No arbitrary caller-created model is accepted by the lossless serializer.

The supported classes are Label, TextBox, CommandButton, CheckBox,
OptionButton, ToggleButton, ComboBox, ListBox, SpinButton, ScrollBar, and
Image with optional supported BMP/JPEG picture data, plus Frames,
MultiPage/Page hierarchies and standalone TabStrips. Custom ActiveX, other
resources, ComboBox/ListBox list or
selectedIndex state, and unimplemented
properties fail loudly. ListBox text/value is rejected because it depends on
unpersisted list state. SpinButton/ScrollBar value is an integer in the
initial supported range 0..100; their binary Position is used instead of a
MorphData Value string. Boolean controls include ToggleButton and accept the
same two-state spellings as the existing compiler.

Geometry uses points converted to the nearest signed-int32 HIMETRIC value.
Root `form.width` / `form.height` address persisted client dimensions. A newly
generated form defaults omitted axes to 240 by 180 points. When editing an
existing template form, omitted axes preserve the baseline dimensions. Legacy
`form.build.*` aliases are rejected by canonical validation. Snapshot
observations alone are not root authoring intent; captured persisted client
dimensions are explicit canonical root fields in the projected FormSpec.

These fields mean persisted MS-OFORMS `DisplayedSize`, not VBFrame
`ClientWidth` / `ClientHeight` or runtime MSForms `InsideWidth` and
`InsideHeight`. No constant offset or outer-to-client estimate is applied.
The pure-Go compiler converts authored points to HIMETRIC using nearest-
integer rounding and verifies the resulting binary `DisplayedSize`. Excel
import/export may normalize that persisted value; snapshots report the
resulting `DisplayedSize`, while VBFrame client values remain companion state
and are not used as authoring seeds. This Excel normalization does not change
the pure-Go rounding contract.

The default control sizes are:

| Classes                                     | Width x height (points) |
| ------------------------------------------- | ----------------------- |
| Label, CheckBox, OptionButton, ToggleButton | 72 x 18                 |
| TextBox, ComboBox                           | 120 x 18                |
| CommandButton                               | 72 x 24                 |
| ListBox                                     | 120 x 72                |
| SpinButton                                  | 18 x 36                 |
| ScrollBar                                   | 120 x 18                |
| Image                                       | 72 x 72                 |
| Frame                                       | 144 x 108               |

Position defaults to zero. Controls are ordered by normalized zIndex with
stable input-order ties. Site IDs start at 1 in that order; NextAvailableID
is one past the maximum (1 for an empty form). Default tab order follows
the same order and explicit indices are retained. Site counts, byte counts,
record lengths, and object extents are computed from encoded bytes.
MS-OFORMS control captions and values use compressed low-byte UTF-16 or full
UTF-16, independent of the project code page. Root form Caption must also be
written to the code-page-encoded `VBFrame` text: Excel Designer inspection can
show the FormControl value while instantiated forms use the VBFrame value.
Generation and root-caption edits keep both representations equal; a caption
that cannot be represented in the project code page is rejected before output
publication. Unedited VBFrame lines and all control Unicode values are preserved.

Image picture payloads are added, replaced, or cleared only through the
explicit `picture.path` and `picture.remove: true` forms. Omission preserves a
retained payload. The compiler unwraps and validates the persisted StdPicture
resource before Designer publication; source bytes remain in the in-memory
`FormSpecPicture.Data` field and are excluded from YAML/JSON. The shared
compiler handles picture input for `form build` / apply, both push backends,
and pack; the Excel bridge reflects its compiled result into the Designer. No
file backend invokes Excel as a fallback.

Errors retain form/control/property context and use
`userform_generation_invalid`, `userform_generation_unsupported`, or
`userform_generation_conflict`. Rejected input returns no partial Designer.
Caller input is never mutated.

New code-behind is generated from code-only text with form attributes and
two new component GUIDs in VB_Base; class identities are fixed constants.
Project addition ensures a Microsoft Forms reference and preserves existing
reference groups verbatim. Missing references use a canonical REGISTERED
Forms 2.0 LIBID with fixed `C:\Windows\System32\FM20.DLL` path, independently
of the build host. Declaration,
module and PROJECTwm bookkeeping are completed by the project writer;
blank and template pack use canonical specs/code for new forms. Template pack
applies supported edits through `CompileTemplate`, which projects the binary
baseline, reconciles source control identities/parents/order by name, overlays
explicit properties, and invokes `CompileEdits`. Omitted properties retain the
baseline; observed snapshot metadata is not authoring intent. Topology changes
outside the Frame/common-control boundary below, and unsupported property
changes, reject the complete operation.

REGISTERED reference identity must come from a canonical Forms LIBID in a
complete sized record. CONTROL reference identity must come from the original
TypeLib GUID at its declared position in the complete extended record. A
REFERENCEORIGINAL, display name, or twiddled/extended LIBID alone is insufficient,
including a Forms LIBID paired with a foreign OriginalTypeLib or a GUID appearing
only in a file path or description. Project addition independently rejects
equal component GUIDs in `VB_Base`, comparing them case-insensitively even
when the caller constructs the module without `NewUserFormModule`.

## Frame hierarchy and structural compilation (Issue #884)

Frame is cache index 14. Its site owns a nested `i<site-id>` storage and has
zero inline object bytes. The child storage contains its own FormControl and
site data in `f`, child object records in `o`, and a Frame `CompObj`. Generated
directory and CompObj CLSIDs both use
`6E182020-F460-11CE-9BCD-00AA00608E01`; CompObj declares
`Microsoft Forms 2.0 Frame` and `Forms.Frame.1`. These identities are bound to
Excel-authored fixtures. All control geometry remains parent-relative.

Frame BooleanProperties sets `DontSaveClassTable` (`0x8000`), so the class
table is omitted entirely, including its count. Writing an empty count here
shifts the site data and causes Excel's insufficient-memory dialog. Generated
root forms without that flag retain a stored empty class table.

`ShapeCookie` tracks descendant membership mutations: additions and deletions
increment the affected container and its ancestors, while sibling reordering
keeps it unchanged. A stored root `VBFrame.TypeInfoVer` must follow the root
cookie; retaining its old value produces runtime error 370 even when Designer
inspection succeeds. Generated forms may omit this text property. These rules
are bound to Excel-authored add/remove/reorder fixtures and runtime checks.
COM `Controls` enumeration can follow retained site IDs rather than persisted
site order. The runtime gate checks membership, parents, types and properties;
pure-Go readback of the saved binary checks the persisted sibling order.

The authoring adapter resolves flat `parentId` and nested `controls` through
the existing normalization/validation contract. It orders siblings separately
by zIndex with stable input ties, then emits deterministic preorder. New
control names are unique across the form. Source IDs identify controls and
parent references in a snapshot; they do not specify binary site IDs. Added
and replaced controls receive binary IDs beyond the retained high-water mark,
while retained controls keep their binary IDs. Nested storage paths derive
from the owning Frame and binary ID, so a moved Frame subtree follows its new
parent. Retained same-name, same-type controls keep their persisted payloads;
properties omitted from their source spec remain unchanged.

During structural edits, added/replaced controls with no explicit TabIndex
receive the lowest unused value among their final siblings in zIndex order.
Retained values (including reparented controls) and explicit values, including
property-bag aliases, are reserved first and remain unchanged. Existing or
explicit duplicate values are not renumbered. Exhaustion of 0..32767 rejects
the edit atomically.

`oforms.ApplyTopology` accepts an explicit complete control tree through named
parent relationships and optional definitions for additions/replacements. It
validates a signed input, clones its persistence state, retains existing
payloads, updates owning site/object streams, and emits only reachable storage
subtrees. Missing controls are deleted. Existing properties omitted from a
template spec remain unchanged. Reparenting keeps omitted position values
relative to the new parent. Ordinary serialization still rejects arbitrary
changes to the lossless model.

Changes to unknown class tables, nonstandard depth/type records, extra
container bookkeeping fail loudly. MultiPage/Page/TabStrip use the modeled
bookkeeping below. Unchanged specialized subtrees remain byte-preserved when supported
Frame controls elsewhere change. All resulting Designer bytes are reparsed
before returning a signed model; publication remains transactional at pack.

## MultiPage and TabStrip compilation (Issue #885)

The [MultiPage and TabStrip contract](userform-multipage-tabstrip.md) defines
authoring hierarchy, scoped tabs, selection and geometry boundaries. The reader
binds Page ownership and x-stream IDs to an unnamed hidden TabStrip, retains
transition records, capacity and unknown flags, and signs derived semantic
state as well as raw records. Empty Excel-authored MultiPages can retain cached
tab arrays; x remains authoritative and no-op replay preserves those bytes.

Controlled topology changes reconcile hidden tab arrays, page storages and x
records. Changed tab collections emit complete flag arrays, because Excel can
ignore a short array after growth. Selection follows retained identity unless
explicit template selection requests a final index; removal falls back to the
first remaining item, while empty collections expose -1. Nonstandard dependent
layout edits reject atomically. Ordinary serialization still rejects arbitrary
model mutation.

Saved/reopened Excel fixtures and local runtime commands are recorded under
`compiler/testdata/multipage-excel-authored` and `multipage-excel-generated`.
These gates are developer-only and are never run by ordinary tests or CI.

## Structural validation

The reader and serializer return `oforms.ErrMalformed`, wrapped by an `oforms.ParseError`
carrying storage path, stream, byte offset, and structure, when any of these
invariants fail:

- required top-level `f`, `o`, `\x03VBFrame`, or `\x01CompObj` streams are
  missing;
- a version, length-prefixed field, record boundary, or alignment step leaves
  its enclosing stream;
- expanded `SiteDepthsAndTypes` entries do not equal `CountOfSites`;
- `CountOfBytes` does not end at the expected site-data boundary;
- the sum of site `ObjectStreamSize` values differs from the `o` stream size;
- a container site lacks its matching `i<site-id>` storage, a non-container
  claims one, two storages claim the same ID, or a child storage has no owner;
- a known property record leaves unexplained bytes outside an explicitly
  supported opaque tail.

The resource limits are 64 MiB per designer stream, 65,535 sites per form, and
64 nested container levels. External image assets have a separate 16 MiB and
16-million-pixel bound, defined in `userform-picture-assets.md`. Counts and lengths are checked against remaining
input before allocating or slicing. Serialization validates all forms before
the enclosing CFB is published. A malformed retained count, length,
`ObjectStreamSize`, or nested ownership relationship therefore fails instead
of producing a partial `vbaProject.bin`.

## Typed appearance edits

The five practical TextBox/ComboBox fields additionally follow
[userform-practical-properties.md](userform-practical-properties.md), including
bit-preserving edits, wire versus creation defaults and pending Excel acceptance.

The typed editor contract adds partial Font edits for supported StdFont and
TextProps records, RGB/system/raw-OLE colors and applicable numeric appearance
enums. Persist omitted font members and unrelated record state unchanged.
Known system colors retain their system identity; unknown OLE values retain
all 32 bits. Never replace persisted font information with browser defaults.
Unsupported or opaque font mutation fails instead of rebuilding lossy state.
All authoring paths use the shared canonical compiler; no per-property COM
fallback is introduced. Source no-ops retain the existing lossless contract.
TextProps FontHeight is measured in whole twips (0.05 pt); StdFont size uses
1/10000 pt, independently of host DPI. Reject unrepresentable updates rather
than rounding silently. Reject explicitly empty font names and non-ASCII
StdFont face-name updates. Preserve existing opaque font data on no-op.
TextProps Bold updates set FontWeight to 700/400 as well as the FontEffects
bit. In focused Excel observations, the bit alone left Weight at 400 and the
font regular; projection honors an explicit weight over the bit.
Page exposes none of Font/ForeColor/BackColor/BorderStyle, and CommandButton
has no TextAlign. Typed appearance validation uses UFV021; UFV019 is reserved
for Tab validation.
See [userform-property-editors.md](userform-property-editors.md) for scope and
verification requirements. These requirements are distinct from the historical
Excel fixture evidence recorded below.

## Verification

The committed Excel-authored corpus also includes the common-control,
Frame, MultiPage, empty-page, and property-mutation projects maintained under
`compiler/testdata`. `TestExcelAuthoredCorpusNoOpRoundTrips` reads each project,
discovers every form and compares all serialized Designer streams and storage
metadata byte-for-byte. These checks run without Excel or Python. The corpus
currently reuses the focused fixtures; it does not claim a complete survey of
every fixture category in Issue #888.

Focused corruption tests cover missing and mis-sized `o` streams, inconsistent
depth runs, orphan storages, unsupported code pages, and structurally bounded
opaque controls. Native Go fuzz targets exercise the public CFB-to-form reader
and nested-storage traversal, the `f` stream parser, individual Site records,
and class-specific control property records. Every successfully parsed form
must serialize with identical Designer stream bytes and storage metadata.
Linux CI runs each target for 30 seconds from the committed Excel-authored
seeds. Serializer tests also cover CP932 text and reject malformed retained
data and unsupported semantic mutation.
Projection tests cover common properties, nested parent relationships,
snapshot-only opaque controls, validation boundaries, and repeated byte-stable
JSON output. `TestProjectMatchesExcelBackedSnapshot` can additionally compare
the canonical supported control state from an Excel-authored snapshot with the
pure-Go projection of the same workbook. Set
`XLFLOW_PROJECTION_PARITY_WORKBOOK` and
`XLFLOW_PROJECTION_PARITY_SNAPSHOT` to run this Windows/Excel integration test.
Direct COM root-size observations are excluded from this parity comparison
because Excel reports outer Designer dimensions. The generated-form gate
checks canonical dimensions against MS-OFORMS `DisplayedSize` and binary
readback. VBFrame client values are not the snapshot or authoring oracle.

Compiler tests cover edits, string growth/shrink, untouched controls and
subtrees, stale input, alias conflicts, range errors, and atomic failure.
`scripts/test-userform-mutation-e2e.ps1` is a developer-only Excel gate:
its create phase records persistence observations; its verify phase compares
compiler output against expected Designer properties and runs a sentinel.
Verify executes workbook VBA with the developer's Excel authority: use only
the trusted generated baseline and known compiler-produced derivatives.
Read-only opening and disabled events do not sandbox the explicit sentinel;
property comparisons do not authenticate workbook code. Do not run verify on
an untrusted workbook in a credential-bearing developer environment.
An optional new `NormalizedWorkbookPath` saves and reopens an independent
artifact in the same owned Excel instance. The gated Go tests
`TestGenerateExcelMutationArtifact` and `TestReadExcelNormalizedArtifact`
prepare the file-level output and validate the normalized VBA project. They
are skipped unless their documented `XLFLOW_MUTATION_*` environment variables
are supplied. These Excel gates are never ordinary CI tests.
