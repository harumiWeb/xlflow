# Native practical TextBox and ComboBox properties

Issue #1048 (parent #1024) adds five optional typed properties within schemaVersion

1. They use the existing shared contract, semantic edits, completion/hover, LSP
   property descriptors, native compiler and file-backed push/pull. No VBA initializer
   is synthesized. The Webview consumes LSP descriptors rather than maintaining its
   own applicability or validation table.

| Control  | Property             | Values                                   | Native storage            |
| -------- | -------------------- | ---------------------------------------- | ------------------------- |
| TextBox  | `multiLine`          | boolean                                  | VariousPropertyBits bit31 |
| TextBox  | `enterKeyBehavior`   | boolean                                  | VariousPropertyBits bit20 |
| TextBox  | `wordWrap`           | boolean                                  | VariousPropertyBits bit23 |
| TextBox  | `scrollBars`         | 0 None, 1 Horizontal, 2 Vertical, 3 Both | MorphData bit5, one byte  |
| ComboBox | `showDropButtonWhen` | 0 Never, 1 Focus, 2 Always               | MorphData bit18, one byte |

The scope is intentionally narrower than all properties available in MSForms.
For example, the runtime TextBox drop button and Label WordWrap are not newly
supported authoring fields. Wrong controls/types and out-of-range enums fail
with the exact property path. Explicit false/zero are persisted, independently
of any other bit. Changing one flag retains every other flag, padding, strings,
opaque tails and unrelated records through the existing lossless writer. Omitted
properties in template edits retain existing native state. Unsupported unknown
native state is retained by the binary model, not invented in declarative source.

Optional null follows the existing source contract: semantic edits preserve
presence and null separately; compilation treats a null typed pointer as no
authoring override. It is not deletion or a request to restore defaults. Explicit
empty text/value and false/zero stay concrete. UI display defaults never enter
the source. Removal/reset of persisted properties is not introduced.

Legacy `observed` copies of these five fields and `textAlign` are retained as
snapshot-only values, including false, zero and explicit null, across YAML/JSON
parse/serialize cycles. They never populate authoring fields or Property Grid
values. Their existing per-control type/enum rules remain enforced. A built-in
type overridden by a custom ProgID does not gain typed authoring properties;
raw source diagnostics and typed compiler validation reject the same concrete
fields. Validation errors retain `SpecError.Field` on new, template, topology
and property-edit compiler paths instead of replacing it with a generic phase.

The source container must be exactly `observed`, even when its value is null or
a canonical container is also present. Its six tracked child keys require
canonical camelCase spelling in raw source validation and DTO decoding.
Noncanonical spellings such as `Observed` or `MultiLine` are rejected at their
exact paths, including null values; their spelling-specific diagnostic must not
be replaced by a generic unsupported-property error. This intentionally rejects
some noncanonical spellings that older readers accidentally accepted or dropped.

The five new concrete observed values require a matching or omitted built-in
ProgID; whitespace-only ProgIDs are omitted for this purpose, consistent with
ControlProgID and authored validation. Legacy `observed.textAlign` remains
accepted as snapshot-only metadata even under a custom ProgID, preserving the
old read workflow. Its type, enum and control-type restrictions still apply.
This exception does not permit authored textAlign or a new native custom-control
override. A mixed snapshot rejects an invalid new value while retaining the
legacy alignment boundary. Explicit null supplies no concrete typed value and
remains distinct from absence, without changing native intent. Native custom
control generation support is unchanged.

## Reader compatibility and rollback

`schemaVersion: 1` alone does not guarantee compatibility with an older reader.
File pull can emit the five new fields from already saved native flags/enums,
even when no authored property was changed. A compatible CLI must include this
PR's five-field reader contract (first implemented at `6f697828`) and the
applicable observed-value fixes; use a current build containing PR #1059 and
its matching Designer. No release version has been assigned to this feature.
The pre-PR reader at `0f84bd83` rejects the newly extracted fields rather than
silently ignoring them. The same canonical source validation is used by build,
pack and file push; an older Designer/CLI cannot safely consume the new source.

Before the first pull or source publication with the new producer, preserve a
version-controlled or backed-up copy of the existing compatible canonical specs,
code sidecars and referenced assets, plus the relevant workbook backup. Upgrade
all CLI readers used by collaborators and automation first, then the matching
Designer extension, and reload/restart its LSP before opening/publishing the
affected source. Updating the extension alone does not upgrade its selected CLI.

Rolling back only the executable leaves newer source in place and does not make
it readable by the old toolchain. Restore the saved older-compatible source
snapshot as well, with the corresponding workbook state when needed, before
using the old reader. Do not delete the new keys blindly: doing so discards
settings and is not a lossless rollback or a supported compatibility mode.

## Wire defaults and existing creation behavior

MS-OFORMS specifies the MorphData omission default of VariousPropertyBits as
`0x2c80081b`: MultiLine false, EnterKeyBehavior false and WordWrap true. xlflow's
existing TextBox/ComboBox creation path writes `0x2c80481b` explicitly, including
Editable; this change retains that behavior. A missing ScrollBars field means
None. A missing ShowDropButtonWhen field means Never. Extraction leaves missing
fields absent instead of fabricating evidence of application creation defaults;
when VariousPropertyBits exists, extraction exposes its three concrete booleans.

VBA documentation describes a newly created ComboBox's ShowDropButtonWhen as
Always, while the wire omission default is Never. The existing repository-authored
Excel16 baseline explicitly stores `ShowDropButtonWhen=2`. Creating a FormSpec
ComboBox with the property omitted retains xlflow's existing wire omission. To
request Always, author `showDropButtonWhen: 2`. Explicit 0/1/2 all round-trip.

EnterKeyBehavior has its documented Enter behavior only with MultiLine true;
WordWrap is ignored when MultiLine is false. Store combinations independently
without rejecting or rewriting otherwise valid settings. Scrollbar visibility is
content/layout dependent. Designer text/wrap/overflow is an approximation, not a
runtime input simulation: Enter does not run form navigation, and Focus drop
buttons stay hidden in the static preview. Omitted/null drop-button values use
the wire default Never in preview, correcting the former unconditional arrow.

## Evidence and unsupported boundaries

No new Excel capture or oracle run accompanies this implementation. Tests consume
the previously committed, repository-generated fixtures described in
[`excel-authored/README.md`](../../internal/vba/userforms/compiler/testdata/excel-authored/README.md).
Their provenance is Excel 16.0 build 17932, a repository-owned empty-workbook
harness, and no downloaded workbook or third-party code. The implementation adds
no Office files, private screenshots, TypeLib/registry captures or copied Microsoft
documentation. New test inputs are repository-authored synthetic FormSpecs.

The saved baseline explicitly stores TextBox flags `0x2c80481b` and ComboBox drop
button 2. These bytes corroborate those saved settings; synthetic repeated binary
round trips do not confirm new runtime behavior in Excel.

Existing unbound ComboBox/ListBox AddItem and ListIndex evidence showed list
items and selected index disappearing after save/close/reopen, with ComboBox
Value persisting separately. Nonempty `list` and any unbound `selectedIndex` remain
rejected. Persisted Value is not list persistence or selection proof. RowSource
and other Office versions remain unverified. No hidden initialization VBA is added.

CommandButton does have a TextProps record; ParagraphAlign describes horizontal
justification and has a wire default of Left. This alone does not establish a
public MSForms TextAlign property or its rendering behavior on a CommandButton.
The saved baseline ButtonMain explicitly stores ParagraphAlign 3 (PFA_CENTER).
The previous new-control generator omitted it and therefore used wire Left.
New CommandButtons now explicitly store 3 to match that native creation evidence;
existing-template edits retain their original paragraph setting. This is a
horizontal generation-default correction, not a newly exposed alignment field.
The existing typed contract rejects CommandButton `textAlign`, and inspection of
the native CommandButton fields provides no independent vertical-caption field.
PicturePosition is positioning relative to a picture, not a general vertical
caption alignment setting. No horizontal/vertical field is added. The existing Designer approximation
centers button captions on both axes; that is not proof of Excel appearance.

Fresh sequential Windows Excel acceptance is **pending** for generated multiline,
Enter, wrap/scroll/drop-button behavior and both button caption axes. Issue #1048
and parent #1024 must stay open until that acceptance is separately authorized
and completed. Linux file workflows demonstrate persistence, not VBE compilation
or interactive behavior.

## Primary references

- [MS-OFORMS VariousPropertiesBitfield](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/c38cc3f9-969b-45da-ab41-b361c044431e)
- [MS-OFORMS VariousPropertyBits defaults](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/7a72ac4a-39d9-4e2b-829e-19e3e9a1f60d)
- [MS-OFORMS MorphDataDataBlock](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/8a95d726-067d-4cd0-8fd9-3a4b6cc6188d)
- [MS-OFORMS ShowDropButtonWhen](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/3d25f38b-a5fb-4163-9615-3c31554d06da)
- [VBA ShowDropButtonWhen](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/showdropbuttonwhen-property)
- [VBA EnterKeyBehavior](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/enterkeybehavior-property)
- [VBA MultiLine](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/multiline-property)
- [VBA WordWrap](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/wordwrap-property)
- [MS-OFORMS CommandButton example](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/7e0b117f-bfc1-4a06-bb42-9594e9a2b4e2)
- [MS-OFORMS ParagraphAlign](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/de5bbeab-a3dc-4e1d-bcbd-ff35f064fe01)
