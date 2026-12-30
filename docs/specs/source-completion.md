# Source completion and Modules declarations

The Go declaration index is the source of truth for VBA source completion.
Completion queries use its prefix, exact-name and module postings; they do not
start a workspace-wide semantic analysis. Open documents mask saved entries,
including unsaved `Attribute VB_Name` changes. Pending overlays must not revive
old declarations. Procedure locals are loaded only for the requesting procedure.

## Qualifiers and contexts

Standard module names are prefix candidates in statements, `Call`, value RHS
and `As` positions. A module is a qualifier requiring a following dot, not a
value or a variable type. `New` does not acquire standard-module candidates.

| Source expression                               | Candidates after the dot                                                                            |
| ----------------------------------------------- | --------------------------------------------------------------------------------------------------- |
| `ModTools.` in a statement                      | Accessible procedures, constants, module variables, Enum members and Enum qualifiers                |
| `x = ModTools.`                                 | Constants, variables, Enum members, Functions, Property Get and Enum qualifiers; no Sub or UDT type |
| `Call ModTools.`                                | Sub and Function declarations; no constant, type or property accessor                               |
| `Dim rec As ModTools.`                          | Accessible standard-module UDT types; no procedure, value or Enum type                              |
| `x = PublicMode.` or `x = ModTools.PublicMode.` | Members of that accessible source Enum                                                              |

An Enum qualifier in a value completion list requires a further dot and member;
the Enum type itself is not a scalar value. `As ModTools.PublicMode` is not
offered, although the same Enum remains available unqualified in type positions.
Private declarations are visible only within their source module, including
self-qualified access. Enum members inherit the Enum's visibility and are not
procedure locals merely because their declaration has a `parent`.
An omitted access modifier on Const means Private; the Go symbol extractor
normalizes that default so completion and the inspect-backed Modules panel agree.

Value binding respects local/parameter and enclosing-module shadowing before
project module qualifiers. Type binding has its own namespace: a local variable
named `ModTools` does not hide `As ModTools.PublicRecord`. A source module takes
precedence over a referenced COM namespace of the same name. A typed local
receiver still uses the existing TypeDB member resolver; Object/Variant locals
must not fall through to an unrelated source module or COM namespace.

Ordinary source class names are not standard-module value qualifiers. Existing
document/UserForm default instances and explicitly predeclared classes retain
their useful member path. General source class/UDT **instance** member resolution
and source-root component classification are separate contracts and are not
expanded here.

Within one caller-owned `.frm` document, an explicitly predeclared UserForm
also feeds the existing expression-type, hover and member-completion path:
`CustomerForm.txtName.Text` uses that owner's supplied control type. This
additional positive requires a trusted `form` module kind, a recognized complete
UserForm designer, a matching explicit `VB_Name`, and exactly one Boolean
`VB_PredeclaredId = True`. Conditional directives, recovered source, conflicting
identities, duplicate controls, and visible value declarations that shadow the
form name withhold this path. Omitted/false/unknown attributes and ordinary
classes gain no new qualification. Existing root binding and `Me` behavior remain
separate contracts.

Projected control fields carry a return type only for that trusted same-document
owner and an existing matching TypeDB type. Neither a FormSpec name nor a supplied
or saved sibling Designer establishes this additional typed default-instance
path. Split-source unsaved Designer reconciliation and cross-document source
instance chains remain separate work. Revision-scoped expression resolvers retain
their own document/control snapshot; a renamed or removed control cannot borrow
an older revision's new positive. Partial metadata and unknown controls remain
inconclusive: these positives add no value-absence proof, diagnostic rule,
severity change, or expansion of the standard-module VB029 read gate. The focused
source tests do not establish a new VBE observation or oracle binding.

Additional positive knowledge does not authorize its diagnostic use. The
expression/provider adapters opt into that knowledge per query; shared private
resolution remains conservative. Diagnostic consumers use
`ResolveDocumentExpressionTypeForDiagnosticsAt` or the prepared resolver's
`ResolveDiagnosticAt`, including batch/realtime and default-member consumers.
Consequently `Set CustomerForm.txtName.Text` gains no new VB037 from this slice,
while existing `Set Me.txtName.Text` and typed-local errors remain unchanged.
Positive and diagnostic queries can share immutable indexes without sharing an
applicability decision.

The prepared resolver validates same-form qualification alongside its existing
revision-owned control lookup. Queries reuse that immutable result rather than
reacquiring the parsed tree lease during an outer realtime visit. Typed Designer
field completions also yield to visible local/parameter declarations, preserving
the established lexical completion path; explicit Me/default-owner control
access retains its positive metadata.

For positive Me queries and the additional explicit-owner path, `Controls(...)`
selects a supplied control only from one complete string-literal argument.
Concatenation, variables, parenthesized expressions, additional arguments, trailing calls and unclosed
input remain unknown; no constant-expression evaluator is introduced. Doubled
quotes are decoded only after the complete literal is established, and a missing
supplied name remains inconclusive. This also filters aliases inferred from a Me
control access. Existing diagnostic consumers retain their prior key-selection
behavior, including the computed-key Set diagnostic; no new native evidence is
implied by retaining it.

Relative With hover and completion use a separate positive purpose that filters
control keys without granting the additional explicit-owner eligibility. An
unresolved control receiver cannot borrow a surrounding With receiver or fall
through to general identifier completions. An independently resolved inner
receiver still supplies its own type. Unrelated unknown With receivers retain
their existing behavior; general With binding is outside this correction.

Member hover retains a rejected control receiver as a handled, unresolved member
position. It cannot fall back to an unrelated unqualified Designer control with
the member's name. Identifier hover also uses positive key selection when
refining an Object alias from a Set assignment, while preserving literal aliases
and concrete declared types. These hover adapters do not change diagnostic
inference or establish that an unknown runtime control is absent.

Positive alias queries may recover a complete explicitly continued assignment
before validating a Me.Controls key in an existing UserForm receiver. Recovery
uses the owned source offsets and procedure boundary, stops at the first
noncontinued physical line or unquoted colon, and does not borrow future text
beyond the query. Quoted underscores are preserved; unclosed strings and
uncertain continuations remain unresolved. The shared physical-line assignment
index and diagnostic inference keep their existing behavior. Recovery does not
authorize a quoted prefix or introduce constant-expression evaluation.

Before joining explicit continuations, positive recovery checks the physical
line prefix before the indexed RHS for an unquoted apostrophe comment. Such a
comment cannot supply a recovered control type; apostrophes inside strings,
including doubled quotes, do not reject a live assignment. The guard also checks
every quote-aware colon-separated statement in that prefix for a complete
case-insensitive Rem keyword followed by its end, ASCII space or tab. Once Rem
starts a comment, later colons belong to that comment; checking only the last
statement would wrongly recover `Rem note: Set alias = ...`. Quoted Rem, quoted
colons, Reminder identifiers and live colon-separated assignments remain code.
This local positive guard does not filter the shared assignment index, change
diagnostic inference or correct existing noncontinued-comment behavior.

Recovery uses the index's existing CR/LF/CRLF line starts and ends without
rewriting authored bytes. This aligns the positive adapter with the established
position/index contract; it does not expand raw parser acceptance or remove
existing CR-only parser diagnostics. Supplied trailing members are validated by
the existing full-chain resolver, while unknown members remain inconclusive.
For a query after a colon on the closing line, the selected statement's end is
compared with the exact query offset. Line-only expression APIs still query the
line start and do not gain knowledge of later statements. Recovered receiver
provenance also prevents unrelated control-name hover fallback for scalar,
Variant or unresolved member-chain results; diagnostic inference is unchanged.

The binding rules follow [MS-VBAL simple names](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/e3af3398-f090-40db-ade6-de3a93589c76)
and [member access](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/af3a4059-3059-4e79-8aa5-685324fb266a).
The [VBA Enum statement](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/enum-statement)
specifically disallows module-qualified Enum types. Local VBE controls confirmed
the distinction between that type position and `Module.Enum.Member` values, and
between same-module and foreign Private qualification. Completion does not
change analyzer diagnostics or treat editor protocol tests as VBE evidence.

## Explicit owned form positive API (A1)

An API-only producer can prepare `intel.PrepareOwnedFormPositiveView` from an
`OwnedFormPairInput`, then bind it through
`Analyzer.NewPositiveFormQueries(current, view)`. The producer must already own
the explicit code/Designer relationship: a `form` code-behind `.bas` and a
separate raw `.frm`, a component name, owner identity, nonzero lifecycle and
generation, document versions and SHA-256 pins of the exact source bytes.
Paths are canonical logical or absolute identities, not discovery requests.
Basenames, event-only associations, FormSpec names and matching digests do not
establish ownership. The assertion is trusted producer input, not a security
credential. An adapter must not manufacture it from inferred associations.

Preparation validates detached syntax, recognized complete Designer identity,
module-name consistency and unique control names. Conditional, incomplete,
conflicting and colliding inputs are rejected. A supplied analysis snapshot must
match and remain owned during construction; preparation never leases its tree.
The immutable view retains copied control facts without parsed resources.
Queries copy source and TypeDB data and expose only `ResolveAt`, `Hover`,
`Completions` and `Close`, with no diagnostic methods. The executable Go example
in `internal/vba/intel/form_positive_example_test.go` demonstrates the caller.

Only explicit `Me.control` and `Me.Controls("complete literal")` receivers gain
these control facts, subject to existing TypeDB availability and full-chain
member lookup. Missing or False `VB_PredeclaredId` does not prevent the existing
Me-instance positive and grants no default-instance eligibility. Bare names,
aliases, relative With, default owners, computed/wrapped keys and unclosed input
gain no new positive. Partial metadata and unknown names do not prove absence.
Hover/completion return actual member payloads and UTF-16 token replacement
ranges, without global fallback or adding controls to the root Me list.

The facade rejects empty member segments, trailing-dot expression inputs and
unbalanced call/string input before shared resolution. A completion dot trigger
still resolves its complete receiver before the dot. Its own quote- and
parenthesis-aware receiver extraction excludes statement prefixes such as
`Debug.Print` and `If`, preserves spaces inside complete Controls calls, and
cannot borrow Me from a qualified receiver, quoted text or a closed enclosing
call. A provided control view belongs only to the initial Me instance: once a
non-control member such as Caption returns String, later hops cannot reuse that
form's controls. These bounds apply to the supplied-view purpose only; existing
ordinary resolution and diagnostic applicability are unchanged.

The facade's provider guard also excludes Rem comments after a conditional
Then or Else boundary, including tabs and colons inside the comment. It uses
the existing read-only lexical statement bounds without changing diagnostic
callers. Quoted keywords/colons, named arguments inside calls, member names and
live branch expressions retain their actual hover/completion payloads. Lexical
controls for parser-rejected inputs do not establish accepted producer syntax.

Before the date-aware scan, the facade checks complete branch-start Rem tokens
outside strings/calls and qualified member names. This provider-only prepass
does not pair hash delimiters: a Print file-channel marker cannot borrow a hash
inside the trailing Rem comment and conceal Else Rem. Live date literals/file
channels, quoted tokens, named arguments and identifier boundaries remain code.
It does not change the shared statement scanner or diagnostic applicability.

Binding checks the complete owner/lifecycle/generation, component, path, URI,
version and source-hash cohort. A well-formed mismatch withholds controls without
disk or sibling fallback. Producers must change lifecycle on reopen, generation
when either revision changes, and bind a new current request. An existing query
remains an old immutable cohort; it cannot detect external edits by itself.
`Close` waits for its readers and releases its copies without retiring caller
snapshots; later queries are unknown/empty. Independent queries may share the
view. Callers must not mutate inputs or the TypeDB concurrently with construction.

No ordinary CLI/LSP producer opts in. A separate one-shot CLI producer is
specified below. Shared loader, invalidation,
canonical-FormSpec, unsaved-sibling association and shared binder/cache contracts
are unchanged. The capability is positive-only; diagnostic queries retain their
existing payloads, including typed Set errors. This API does not fix arbitrary
outer-tree-read reentry in the existing public Hover provider, prove parser
acceptance of additional newlines, or provide native VBE/oracle evidence.

## One-shot explicit pair CLI (A2a)

`inspect form-positive` is the only CLI producer opting into A1. The ordinary
configured-source adapter below is separate from this explicit-pair API. A1 requires the
current project's config and a single flat version-1 JSON manifest. The exact
seven fields are `schemaVersion`, `component`, `assertion`, `code`, `designer`,
`codeSHA256` and `designerSHA256`. The assertion must be `explicit-owned-pair`.
Unknown/duplicate/case-variant fields, trailing JSON and unsupported versions
are rejected. There is no implicit manifest path, list or automatic pin update.

Manifest, code and Designer paths are canonical slash-separated relative paths
from the current project root, not from the manifest directory. Absolute,
traversing, aliased/symlink and colliding physical identities are rejected. Code
must already have `form` eligibility under the existing configured inventory;
Designer must be a raw `.frm` inside the configured forms root. These filters
do not establish a relationship. The manifest's explicit ownership assertion
selects the pair even when their basenames differ; no sibling is discovered.

The producer reads only the specified regular files into request-local owned
copies. UTF-8 without BOM and exact source-byte SHA256 pins are required, followed
by A1's detached syntax/identity/qualification checks. Owner identity combines
the canonical manifest path and manifest-byte SHA256; lifecycle/generation are 1
and document versions are 0 within this saved request. No object or state is
reused between requests. Disk edits after reading do not mutate the snapshot;
the next request rereads both files and must match the supplied pins. This is
pinned snapshot semantics, not an atomic filesystem transaction or a security
credential. There is no watcher, last-good fallback or shared invalidation.

Only `--query hover|completion` is exposed, with required `--position` in
1-based line/UTF-16 character coordinates. Positions outside the source or
inside a surrogate pair are rejected; the line-end insertion position is valid.
JSON `inspect` contains target `form-positive`, schemaVersion 1, the validated
manifest/revision, 0-based Position, Hover (or null), and Completions (or []).
Nested A1 payloads retain their Go field names and full 0-based UTF-16 ranges.
Both absent payloads mean a successful unknown result, never an absence proof.
The embedded TypeDB is partial, with its warning returned. No generated cache,
reference acquisition, workbook/Excel/WSL delegation or LSP producer is invoked.

The command always emits the normal JSON envelope. Explicit `--format json` is
accepted; other explicit formats fail. Setup/input failures use
`form_positive_input_invalid`/exit 2, except source encoding failures retain the
existing `source_encoding_invalid`/exit 1 projection. Config errors retain
`config_error`/exit 2. Unexpected embedded/query failures use dedicated error
codes and exit 3. Ordinary lint/analyze/CLI/LSP diagnostics and shared resolver
authority are unchanged. This slice does not close #1047 or its parent gates.

The leaf's explicit JSON-only policy also covers flag/argument validation and
root preflight errors, before RunE. Other CLI output defaults are unchanged;
help remains normal CLI help. Invalid manifest UTF-8 is rejected before JSON
string decoding, so those invalid bytes cannot silently select another path
through replacement characters.
Valid Unicode filenames, including a literal U+FFFD, retain their normal meaning.

Only controls declared in the `.frm` text are supplied. Controls stored only
in the paired `.frx` have no supplied facts and remain unknown. Recognizing a
GUID-root exported form does not read its binary control stream or establish
native VBE acceptance.

## Protocol and panel

Module, Enum, Enum member and UDT candidates use LSP Module, Enum, EnumMember and
Struct kinds; source class types retain Class. Source replacements use UTF-16
ranges and include Unicode identifier prefixes. The client keeps normal typing
and dot triggers; no alphabet-wide trigger list or additional suggestion timer
is required.

The Modules tree consumes `xlflow --json inspect symbols` with its existing
default visibility. Alongside procedures, it displays top-level Const, Enum and
UDT declarations. Enum members are children of their Enum. All declarations
navigate to the CLI-provided file, line and column and have a separate context
without Run/Test actions. UDT fields are not independently parsed by the client.
The panel converts the CLI's UTF-8 byte column to a UTF-16 editor position using
the source line, including declarations after non-ASCII constant initializers.

The focused Extension Host test uses a freshly built executable:

```powershell
$env:XLFLOW_VSCODE_DEBUG_PATH = '<absolute path to current xlflow.exe>'
rtk pnpm --dir editors/vscode test:completion
```

It checks actual provider requests, incremental editor typing, the rendered
automatic suggestion widget, real inspect data and editor navigation. Provider
results, rendered widget observations and VBE compile evidence are distinct
verification surfaces.

## Ordinary configured UserForm positives

Explicit `Me` hover first preserves a unique, unconditional module declaration
from complete current code, including authored fields and procedures. This
source-only path does not consult Designer controls or global-name fallback;
ambiguous/recovered declarations do not bypass the unknown-control guard.
Distinct Property Get/Let/Set accessors may share this source-positive hover;
existing declaration/signature checks (VB046/VB048/VB049) must accept the group.
Duplicate accessor kinds, mixed declarations and incompatible signatures remain
withheld. The getter supplies the established property declaration hover for
both read and assignment positions; no new receiver or diagnostic authority is added.

Ordinary `lint --json`, `analyze --json` and stdio LSP now consume positive
instance/control facts from the existing configured form source relationship.
In default sidecar mode, `forms/code/<name>.bas` uses the canonical
`forms/specs/<name>.yaml`, `.yml` or `.json` producer. Its existing validation,
normalization and control contract determine supported control identities and
types. A single valid spec is authoritative over legacy compatibility artifacts;
an invalid or conflicting current spec cannot borrow an older `.frm`. Without a
spec, the matching exported `.frm` can supply the existing text control facts.
Binary-only controls, unknown types, absent Designer sources, conditional code
and parser recovery do not gain new typed positives. No FRX read or host probe is
performed. A generic form does not certify an exact reference profile.

The shared value resolver preserves source declarations before adding those
positive form instance/control names. It never turns a missing control or
external name into an absent result. Ordinary CLI capability warnings report
resolved instance/control references and explicitly retain incomplete
expression-reference VB029 coverage. Their `file` identity is project-relative
with slash separators, consistently across lint and analyze, so check/preflight
keep distinct form warnings while deduplicating the same form once.
Known control/member hover and completion
use applicable TypeDB metadata, with UTF-16 token replacement ranges; diagnostic
type inference does not consume this additional positive knowledge.

An authored module declaration at the initial `Me.Name` hop blocks borrowing
the same-named Designer control in positive member chains. Such authored chains
remain unknown here; this connection does not establish module-member typing
from a field or getter return type. Procedure-local names do not shadow explicit
`Me`, and explicit literal `Me.Controls("Name")` keeps its existing behavior.
Direct authored hover validates all property accessors against the existing
selected-range signature diagnostics, including a lone Get. Query-local hover
recognizes `Debug.Print Me.Name` and `Set Me.Name` in the current statement;
quoted/commented prefixes do not gain authored interpretation. This does not
change general expression recovery or the pre-existing generic text hover.
Path-normalization errors withdraw positive control lookup without falling
through to saved Designer metadata; authored declaration resolution is unchanged.

The stdio adapter captures current open Designer/FormSpec revisions for each
request. Unsaved changes and invalid source withdraw outdated positives;
closing a Designer restores saved source, and reopening selects the new editor
revision. Designer open/change/close and watched-file changes also refresh the
associated open code document through the existing diagnostic lifecycle guards.
No pair manifest, digest authoring or developer-only query command is required.
Configured absolute form roots, including roots outside the project, retain
their existing absolute location for source classification, saved positive
queries, sidecar relationships and dependent refresh; relative roots continue
to resolve from the project root. This does not classify unrelated files as forms.
Ordinary CLI encoding preflight retains its existing project-containment
restriction; this source/LSP root correction does not authorize external roots
for those commands.
Source-only callers and documents outside the configured relationship retain
their prior contracts. A1's explicit-pair API remains separate.

Positive legacy `.bas` lookups keep their existing candidate order and do not
gain configured-form ownership or a new module kind. When `ReadFormSource` is
supplied, those candidates are read through that callback; its closed-file
implementation owns disk fallback. A successful empty or invalid overlay stops
the candidate search, and a callback error never triggers a direct reread of
that saved file. Generic hover/completion cannot reintroduce synthetic saved
control fields withdrawn by this query view; actual source declarations remain
available. Shared form readers, symbol inventories and diagnostic payloads are
unchanged. Raw `.frm` queries continue to use their current document source.

The normal positive connection requires complete current code. Completion alone
also admits two narrow current-source CST sequences inside a Sub block: a
qualified `Me.ControlName` call immediately followed by an ERROR dot, or a
single-literal `Me.Controls("Name")` call immediately followed by an implicit
member call whose only missing identifier is at the cursor. Original byte
adjacency and the absence of every other error/missing node are required.
Canonical ownership, current Designer callbacks, lexical boundaries and authored
module shadowing still apply. SourceOnly and outside-owner inputs gain no new
recovery authority. Complete prefixes such as `Me.ComboBox1.Sh` keep their
existing path. Other receiver/statement/recovery shapes remain conservative.
This completion-only view never repairs source or changes diagnostic/hover
recovery guards, the shared producer, or authored-chain typing. Bare-dot edits
replace an empty UTF-16 range at the cursor; they do not replace the receiver.

The #1022 pair is retained as a regression:

```vb
Me.ComboBox1.ShowDropButtonWhen = fmShowDropButtonAlways
Me.ComboBox1.ShowDropButtonWhen = fmShowDropButtonWhenAlways
```

The second line has a supported ComboBox property and external constant. The
first line still lacks independently complete implicit-form and external
absence evidence. It remains incomplete without a blocking VB029; the original
negative acceptance is **unmet**. Standard/form diagnostic guards, external
absence requirements, rule severity and normal startup defaults are unchanged.
Existing independently justified assignment-target VB029 retains CLI UTF-8 and
LSP UTF-16 token ranges. Positive recognition and absence proof remain distinct.

VB093 is a separate spelling warning on lint, analyze and LSP. In the first
assignment above it suggests `fmShowDropButtonWhenAlways`. It requires Option
Explicit, a complete source project, current control facts, a direct
`Me.control.property` value assignment, a bare identifier and one similar
constant in the writable property's known MSForms enum. A single edit or a
missing CamelCase word can qualify. A visible source binding of either name,
a known value, multiple candidates, a computed receiver or a missing Designer
withholds the suggestion. The warning covers the RHS identifier only, never
changes resolution status, never blocks preflight and never edits code automatically. The optional LSP
Quick Fix uses the current project-aware Full publication and changes that
identifier only. It is excluded from Fix All.

Explicit continuations in a direct assignment preserve the identifier children
and physical RHS range. A continued property suffix is not a bare VB029 target.
Ordinary members of another class, document or form require a receiver and do
not suppress a bare suggestion. Visible enum members, standard-module constants
and default instances still protect both spellings. Pending sibling edits
withhold Quick Fix evidence until a current Full result or completed dependency
handoff permits reuse, even with VBA237 disabled.

The artificial MIT project in `testdata/userform-normal-workflow` exercises this
ordinary path. Windows/Linux regressions and Linux actual stdio checks are
source/portable evidence only, not COM/VBE, production Windows LSP, corpus FP/FN
or performance acceptance. Portable-only and ordinary Linux startup are checked
separately; no new oracle result or parent-Issue completion is implied.
