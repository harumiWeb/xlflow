# Changelog

All notable changes to xlflow will be documented in this file.

## Unreleased

- Add portable Excel Range signatures for AdvancedFilter, TextToColumns and
  CopyFromRecordset, plus read-only CurrentRegion and 16 related constants.
  SpecialCells now identifies its required Type argument as XlCellType.

- Report VB045 for a missing required method argument when a bare call,
  a named argument or an empty position skips it on a statically typed
  local receiver.

- Add ten portable Excel Range methods, including AutoFill, PasteSpecial and
  FindNext, and 28 related enum constants. Copy and ClearContents now expose
  their Variant returns. The offline object helper can prepare methods in batches.

- Add portable Excel metadata for 13 WorksheetFunction methods, table and
  filter operations, and sort properties. Describe the required Range argument
  of Sort.SetRange and include four sort constants for offline use.

- Add six portable Excel Application geometry/usable-area Double properties
  through the unchanged object helper, including explicit read-only usable bounds
  and documented state-dependent setter restrictions. Actual UI effects are unverified.

- Support explicit Double property groups in the offline object authoring helper
  and add six source-backed PageSetup margin properties for portable hover and
  completion; printing, unit conversion and runtime setter effects are unverified.

- Add five portable Workbook shared-state/change-history Boolean properties through the unchanged object helper, including explicit read-only MultiUserEditing metadata.

- Add four portable Excel Application display/input-hint Boolean read/write properties through the unchanged object helper and existing receiver paths.

- Add five portable Excel Application path-setting String properties through the unchanged object helper, with explicit read-only metadata for StartupPath, TemplatesPath and LibraryPath.

- Add six portable Excel Application input-setting Boolean properties through the unchanged object-batch helper and existing Workbook.Application edge.

- Add five portable Excel Workbook date-system, calculation and link-setting Boolean properties through the unchanged object-batch helper and existing ActiveWorkbook edge.

- Add six portable Excel PageSetup print-layout Boolean properties through the unchanged object-batch helper and existing Worksheet.PageSetup receiver edge.

- Add five portable Excel Worksheet protection-state and operation-setting Boolean properties using the unchanged object-batch helper, with explicit read-only metadata for two getters.

- Add seven portable Excel Workbook identity, save-compatibility and protection-state properties using the unchanged object-batch helper, with explicit read-only metadata for six getters.

- Add six portable Excel Application Boolean state properties using the existing object-batch helper, including explicit read-only Ready metadata.

- Extend the portable object helper with explicit Boolean/read-only groups and add five Worksheet report-state properties from fixed public sources.

- Add portable Excel PageSetup print-title and header/footer String properties using the existing object helper; PrintArea gains source backing.

### Added

- Add a developer object-batch preparation helper using existing portable catalog bundles, and seven Shape positioning, sizing, rotation and descriptive-text properties; retain the existing Shape.Name signature with pinned public-source provenance.

- Portable Excel Shapes.AddShape factory metadata preserves its required Office.MsoAutoShapeType parameter, four Single coordinates and Excel.Shape return.

- Portable Excel Names.Add metadata now includes eleven Optional Variant arguments; Name.Visible provides read/write Boolean metadata for ordinary analysis and editor consumers.

- Correct portable table collection Count metadata to Long using bounded actual
  VBA observations and PIA corroboration, preserving the conflicting Integer
  documentation and its provenance.

- Expand portable Excel table metadata for collection counts, table display
  settings, column names/indices, row indices and optional column insertion.

- Complete known canonical UserForm controls immediately after a trailing member dot in two narrowly verified current-source CST shapes, while retaining strict hover/diagnostic recovery and ownership boundaries.

- Honor current Designer overlays in positive legacy UserForm queries, including outside-root code, without changing candidate ownership or diagnostic readers.

- Keep ordinary UserForm positive queries from borrowing Designer types after path-normalization errors or authored member collisions; validate lone getters and reject invalid authored hover in supported read/Set statement contexts.

- Keep distinct UserForm capability warnings across check/preflight, preserve absolute configured form roots through sidecar classification and Designer refresh, and skip ineligible batch form source rereads while retaining current-source hash validation.

- Preserve declared method/property/event kinds in member completion, including
  value-returning Excel methods and LSP event items, without changing catalog
  return types.

- Expand portable Excel object metadata for Application, Workbook, Worksheet,
  Range and workbook/worksheet collections using attributed public documentation;
  retain partial coverage and existing reference/version boundaries.

- Restore authored UserForm Property Get/Let/Set group hover using existing declaration and accessor-signature validation, while withholding duplicate and incompatible declarations.

- Preserve authored UserForm field and method hover through explicit `Me` access while keeping unknown or stale Designer controls withheld.

- Connect ordinary UserForm lint/analyze and stdio LSP to saved canonical control metadata and current Designer edits for positive instance/member recognition. Keep unproven form/external absence incomplete, including the original `fmShowDropButtonAlways` typo, and preserve diagnostic authority and normal startup defaults.

- Developer catalog measurement: align saved-cohort project IDs and commit/blob preflight with the declared contract, strengthen duplicate-field regression coverage, and share the selected Python with gold probes.

- Developer catalog measurement: allow an explicit Python 3 executable while retaining the `python3` default, and run evidence-reader Python tests in Linux CI.

- Add an explicit synthetic saved-inventory profile and strictly paired contract-3 evidence to the developer-only bounded catalog measurements, preserving incomplete references and legacy evidence semantics.

- Read saved-form positive query inputs through a request-owned Go `os.Root`; preserve static path and descriptor identity checks and Unix nonblocking opening, and explicitly reject unsupported platforms without a legacy fallback.

- Keep the saved-form query CLI's early validation/preflight failures in JSON and reject malformed manifest UTF-8 before it can select a replacement-character path. Clarify the text-only control limitation.

- Add `inspect form-positive` for one-shot JSON hover/completion from an explicitly asserted, SHA256-pinned saved UserForm code/Designer pair. Ordinary diagnostics and LSP remain unchanged.

- Keep file-channel hashes from concealing conditional Rem comments in the opt-in owned-form API's hover/completion, preserving live date/file-channel expressions and ordinary diagnostics.

- Exclude conditional Rem comment contents from the opt-in owned-form positive API's hover and completion, while preserving live branch expressions, quoted text and existing diagnostics.

- Bound the explicit owned-form positive API to complete member chains and the initial Me instance. Preserve statement-context hover and spaced literal Controls completion without changing ordinary resolution or diagnostics.

- Add an opt-in Go positive-query API for explicitly owned immutable UserForm code/Designer pairs. Supply Me control types, hover and member completion without changing ordinary CLI/LSP association, default-instance eligibility or diagnostics.

- Prevent Rem-commented continued UserForm assignments from supplying positive alias metadata, including comments before later colons. Preserve quoted tokens, live assignments and existing diagnostics.

- Prevent apostrophe-commented continued UserForm assignments from supplying positive alias metadata, while preserving quoted apostrophes, live continuations and existing diagnostics.

- Preserve continued UserForm aliases through supplied trailing members and queries after a closing-line colon. Align positive recovery with existing CR-aware source positions while retaining raw parser diagnostics and unknown-receiver boundaries.

- Preserve literal UserForm aliases across explicit line continuations in positive expression, hover and completion queries. Keep complete-key validation, assignment ownership and existing diagnostic inference intact.

- Keep rejected UserForm control receivers unresolved in member hover instead of borrowing an unrelated control's name. Apply complete-key selection to Object-alias identifier hover while preserving literal aliases, declared types and existing diagnostics.

- Require one complete string-literal Controls key for positive UserForm queries, including Me aliases and nested With receivers. Avoid quoted-prefix type/hover attribution, outer-receiver borrowing and unrelated global completions while retaining literal controls and existing diagnostic applicability.

- Keep additional same-form positive type knowledge out of diagnostic consumers, preserving existing Set errors without expanding negative coverage. Reuse prepared qualification without nested tree reads and preserve local/parameter precedence over typed Designer field completions.

- Resolve same-document UserForm default-instance control chains for expression types, hover and completion when the owned `.frm` explicitly declares `VB_PredeclaredId = True`. Preserve incomplete qualification, shadowing and source-association boundaries without expanding diagnostics.

- Add partial `Scripting.FileSystemObject.GetFileName` metadata with required conservative Variant input and documented String return, preserving scoped local authority.

- Add a public-source partial `VBIDE.VBProject.FileName` read-only String property for historical unscoped metadata; scoped local authority and incomplete-reference boundaries remain unchanged.

- Add partial VBComponent.Type read-only metadata and five component-kind constants for historical unscoped use, preserving scoped local authority and unsupported-reference incompleteness.

- Add partial ADODB.Stream.Mode and nine ConnectModeEnum constants for historical unscoped metadata. Preserve scoped local authority and unsupported-reference incompleteness; runtime state and valid flag combinations remain unmodeled.

- Consume chained call/index groups individually so a known default returning Variant cannot lend its original collection's members or diagnostics to the next group. Reuse the request-local document index for snapshotless parenthesized completion.

- Keep unknown indexed collection results from inheriting the collection's own members and diagnostics, while preserving typed-array elements, known call results and existing element/default metadata. This shared resolver correction adds no guessed Item/default/element facts.

- Add partial VBIDE component collection metadata for Import, Count and Export, and refine the unscoped VBProject.VBComponents getter's return type. Historical curated corrections/fills remain intentional; scoped matching local metadata and unsupported-reference incompleteness remain unchanged.

- Add a public-source ADODB.Stream partial catalog with twelve reviewed members, eight constants and its documented ProgID for historical unscoped metadata use. Configured references remain incomplete without independently applicable metadata; no ADODB profile is inferred.

- Keep lint constant folding and standalone constant-write checks within the configured reference scope, so unavailable external constants do not produce array-bound or constant-write errors.

- Add explicit `lsp --portable-only` startup for check and stdio: use embedded metadata without generated-cache reads or native bootstrap, retain incomplete-resolution warnings, and reject WSL opt-in conflicts before probing. Ordinary startup and explicit TypeDB generation remain unchanged.

- Add eight reviewed public-documentation VBIDE CodeModule member signatures to legacy unscoped editor metadata, preserving incomplete scoped references until independent profile qualification.

- Check frm migration's regular non-symlink, read/write configuration prerequisite under admission before Designer capture and again before artifact generation, while retaining switch-time checks. Artifact-only sidecar repair does not gain this configuration-writing prerequisite.

- Recover failed UserForm migration configuration updates through a verified existing file handle, refusing symlinks or unknown replacement/content state and reporting recovery failures without recreating the configuration. Other configuration scalar writers retain their existing write behavior.

- Preserve migration artifact rollback state before code or Designer spec writes, restoring existing contents or removing recorded new artifacts after truncation or partial-write failures; success bookkeeping still follows successful writes.
- Pad shorter migration configuration writes with ASCII spaces in one write image, preventing a completed write from retaining stale TOML suffixes before final truncation while preserving verified partial-write recovery.
- Separate failed UserForm configuration switches from their verified final state: restore generated artifacts only for exact original `frm` settings; retain generated/overwritten outputs and report manual reconciliation when `sidecar` or unknown state remains, including unverified switch-time open/read failures after preflight.

- Coordinate saved-reference apply and frm-to-sidecar configuration switching with the same project key. Admit source before workbook and retain workbook exclusion from Designer capture through publication or rollback; both modes now coordinate the forms tree with overlapping file pulls before workbook admission, refusing unsupported forms mappings without local fallback. Repair leaves configuration unchanged. Revalidate prepared inputs and preserve cleanup warnings after commit.

- Preflight saved-reference configuration targets before source-tree admission and release the apply lease before rendering success or failure, preserving completed publication while surfacing cleanup warnings.

- Keep successful saved-reference summary logs free of reference names, paths, raw bytes and preview/warning details, including with protected `--out`. Full stdout evidence requires explicit JSON output; separate review files retain the complete inventory. Failure diagnostics and other warnings may contain filesystem paths and still require private handling.

- Keep Linux reference-configuration siblings private until ownership and labels match, then restore an existing access ACL directly without projecting its mask into ordinary group mode. Restore ordinary mode only after verified ACL absence, and refuse indeterminate metadata or restoration failures before copying settings.

- Register saved-reference sibling cleanup before publication Stat, preserve ownership checks and final permission validation, escape PowerShell U+201A path data, and direct macOS manual review to full JSON evidence. Document interruption residuals and the unproven-identity cleanup boundary.

- Refuse saved-reference review-file export and semantic application on macOS before writing because Pure Go cannot verify the required ACL protection; retain stdout inventory/preview with private-output and manual-configuration guidance. Windows/Linux verified security remains supported.

- Preserve unknown leading saved-reference bytes, accept spaced bare semantic TOML headers, and quote PowerShell U+201B path data. Preserve verified Windows/Linux file security during explicit reference application and create Windows review files with a protected current-user DACL; Darwin ACL acceptance remains an unresolved gate.

- Reject saved-reference discovery when the required PROJECTMODULES boundary is missing instead of publishing a misleading empty reference inventory.

- Preserve comments before following TOML tables and recheck cancellation before reference configuration publication; quote saved-reference command hints, require the selected workbook part, and enforce a shared review JSON size limit.

- Add pure-Go saved-workbook reference inspection and explicit reviewed semantic TOML application; preserve wire identities and raw groups, keep project coverage incomplete, and require explicit replacement of authored reference settings.

- Avoid repeated trailing-whitespace scans in the local date-colon check while preserving Unicode whitespace and diagnostic behavior.

- Prevent file-number markers from pairing with Rem-comment hashes while retaining the selected real value assignment before Print or Write output.

- Preserve Set context for dictionary members in With expressions and continued receivers without hiding Single-suffix conditional branches.

- Distinguish trailing decimal points from member dots when preserving conditional Set context.

- Preserve explicit Set context for Then/Else member names separated from their dot by spaces or tabs.

- Recognize tab-separated Set keywords in the local default-member object-context check.

- Exclude Rem comment equations and preserve single-line conditional Set context in default-member diagnostics.

- Keep default-member value diagnostics active after file-number output statements containing quoted markers.

- Preserve object context for colon-prefixed `Set` assignments and array targets containing named arguments or time literals in default-member diagnostics, preventing spurious implicit or unbound default-member findings.

- Expand Office-free MSForms control declarations and initialization members, including list population, text selection, focus, dimensions, and documented default/collection hints; preserve scoped partial resolution.

- Clarify metadata-eligible custom controls in complete tab-order lists and strengthen raw source-state and expected-placement regression checks, without changing runtime behavior.

- Keep formsedit productivity and clipboard operations available for whitespace-only built-in ProgIDs without changing source spelling or custom-control restrictions.

- Align Designer insertion and reparenting with trimmed built-in ProgIDs while retaining custom-control restrictions and separate native generation limits.

- Retain typed UserForm Property Grid descriptors and source editing for whitespace-only ProgIDs, consistently with validation; keep concrete custom ProgID restrictions.

- Treat whitespace-only ProgIDs as omitted consistently, reject noncanonical observed containers before nested lookup, preserve canonical-key diagnostics and retain legacy observed alignment under custom ProgIDs without relaxing new-property or native authoring gates.

- Reject noncanonical tracked observed UserForm keys and mismatched observed ProgIDs consistently; document the compatible-reader requirement, CLI/Designer update order and source-aware rollback for newly extracted schemaVersion-1 fields.

- Retain practical UserForm observations (including explicit null), align custom-ProgID source diagnostics with typed validation, preserve exact existing-form compiler error paths and fix the public FormSpec evidence link for VitePress builds.

- Persist the saved Excel-authored centered horizontal paragraph default when generating a new CommandButton, instead of wire-default Left. Retain existing-template placement and the rejection of public button alignment fields; runtime/vertical caption acceptance remains pending.

- Add native FormSpec TextBox `multiLine`, `enterKeyBehavior`, `scrollBars`, `wordWrap` and ComboBox `showDropButtonWhen`, with shared validation/LSP metadata, Designer editing/approximate preview and Linux file round trips. Preserve omitted settings and unrelated native bits; unbound lists/selection and button caption alignment remain unsupported. Fresh Excel acceptance is pending.

- Update tree-sitter-vba to v0.18.0, preserving corrected logical/comparison expression grouping and loop-condition call ownership in source analysis.

- Expand portable Office common enums and FileDialog metadata, plus unscoped Scripting API knowledge, from a separate licensed offline Tier 2 bundle; preserve partial coverage and keep unsupported Scripting profiles incomplete.

- Expand Office-free VBA, Excel and MSForms positive symbol knowledge with a pinned, licensed documentation bundle and deterministic offline catalog generator; retain partial resolution and existing reference boundaries.

- Fix `xlflow lsp --stdio` hanging or returning code 2 after shutdown and exit. An exit without shutdown now returns code 1.

- Preserve diagnostics for open dependent documents when the document that triggered a project-ready retry closes or reopens.

- Retain project-dependent diagnostic refreshes until scheduler handoff so overlapping open/edit/close/watcher observations cannot lose scoped VB029 updates; keep revision and document-lifecycle guards intact.

- Recognize parser-accepted continued Option Explicit declarations consistently in VB029 value-read and assignment gates while retaining incomplete-reference protection.

- Keep project-local lint available with a warning when the optional TypeLib directory cannot be resolved, reject stale sibling refreshes across document close/reopen, and withhold default-member absence claims from unexpanded TypeLib coclasses.

- Preserve default-member runtime-error classification for a healthy selected generated receiver under incomplete scoped references, and document the legacy no-digest metadata exception without changing loading compatibility.

- Keep WorksheetFunction member and Application dispatch inspections active for healthy selected Excel metadata when unrelated project references or namespaces are incomplete, while retaining conservative external-name absence checks.

- Exclude captured major-zero reference identities with warnings and incomplete coverage, including legacy JSON capture shapes, while preserving explicitly authored major-zero project references.

- Align LSP pre-launch checks with project-scoped startup: optional reference coverage does not require Excel.Application, while database, parser and unscoped builtin checks remain enforced.

- Fix coverage-aware VB029 handling of Option Explicit whitespace, computed-transfer labels, procedure write targets, and workspace parameter isolation; reject omitted semantic reference versions and withhold stale project-dependent cached errors in Fast previews.

- Add conservative captured-reference conversion for internal tools: unknown identities, unavailable sources and null/missing locales retain incomplete reference coverage with warnings, while known references preserve priority.

- Extend shared VB029 value-reference resolution for standard-module expressions when project and applicable external namespaces prove absence; partial metadata stays nonblocking and reports incomplete coverage. Add explicit `[semantic]` project references, align analyze with lint/LSP assignment and loop checks, and replace the separate LSP receiver warning with the shared error contract.

- Read preferred TypeDB alias names from generated metadata rather than merged portable aliases, while resolving to merged canonical declarations and retaining canonical precedence and portable positives.

- Refuse recursive TypeDB clean through a final symlink or junction while retaining shared canonical coordination and explicit canonical-directory clean. Preserve generated explicit-alias priority after canonical type indexing.

- Mark only TypeLib types with member-read failures incomplete while retaining readable declarations and healthy types, preventing unsupported member-absence diagnostics from registry-only caches.

- Preserve generated type priority for qualified names and enumerate canonical global members without following unrelated aliases. Retain readable hidden TypeLib members after descriptor failures, zero-extend native version words, and select only current-platform registry locales.
- Bind capture inspection to the root-selected workbook, reject inconsistent Stored ZIP sizes, translate WSL capture destinations, and retire TypeDB caches without requiring payload-read permission while retaining coordinated generation checks. Tighten fixture eligibility/watchdogs and recovery documentation.

- Keep captured subsets incomplete for flat runtime analysis while preserving scoped snapshot coverage and positives. Inspect opaque-declared workbook bodies, refuse ambiguous registered resource selection, and reject captured major-zero sources consistently with the strict snapshot contract while retaining registry/manual major-zero support.

- Restrict workbook capture and registry TypeLib import to exact same-host registered sources on fixed local volumes before native loading. Reject unsupported aliases and virtual paths, recheck publisher sources, and preserve incomplete inventory when a source becomes unavailable.

- Bind whitespace-normalized runtime metadata outputs to their manifest digests, prioritize generated values over portable global members, reject invalid reference identity fields, and prevent worksheet targets from bypassing capture body inspection with opaque content types.

- Validate direct reference GUIDs and generation output digests, retain generated constant priority across enum groups, and keep generated-only loading within publication boundaries. Preserve legacy cleanup casing and readable TypeLib entries after an entry-level failure. Report lease recovery, publish through the leased canonical destination, and harden supervised capture stream/cancellation and ZIP-directory controls.

- Match explicitly configured major-zero project references to exact metadata identities while retaining incomplete unknown versions and the separate captured-snapshot validation policy.

- Keep inventory-like manual metadata files readable unless their names match the publisher-owned legacy filename or exact 32-hex generation pattern. Isolate builtin-assignment and CLI status fixtures from ambient runtime caches.

- Preserve literal canonical types ahead of synthesized spellings, ignore inventory sidecars case-insensitively, and retain case-insensitive legacy registry command compatibility. Clarify publisher-owned generated filenames and keep metadata fields out of the generated error-code inventory.

- Publish TypeDB revision-6 generations through one manifest commit point, retain the old catalog on precommit failures, and coordinate publishers and clean through a common destination lease. Bind captured inventory paths/digests to the same immutable snapshot, require matching v2 bridge operations, and refuse cleanup of a successor observed after acquisition.

- Support Linux capture-fixture stdin pipes without losing bounded cleanup, reject malformed results and cancellation during final cleanup, and keep legacy registry imports separate from workbook capture. Verify runtime output digests, preserve canonical types and reference-priority winners, translate WSL capture paths, and exclude inventory sidecars from manual metadata fallback.

- Require a matching capture-capable ExcelBridge apphost and verify worker/Excel ancestry before workbook capture. Bound ZIP inspection before entry allocation, validate relationship parts regardless of content type, preserve primary capture errors and pipe cleanup, reject late cancellation/deadlines, and keep restricted-parent values as guards without positive exports.

- Supervise optional workbook reference capture with a dedicated child, a parent-created Excel process handle, ownership handshake, a 60-second operation limit and confirmed cleanup before metadata publication. Timeouts, cancellation and invalid worker identities preserve the old generation and never target other Excel processes.

- Precompute constant sort identities during metadata enumeration, reducing repeated normalization allocations while preserving ordering, duplicate winners and resolver cache identity.

- Require an explicit directory for optional workbook metadata capture, reject unsupported/encrypted/XLM/external-content packages before COM, preserve unavailable references conservatively, and correct TypeLib variable restriction flags and registry locale selection. Supervised capture bounds modal/stalled COM calls; OS process creation and abrupt supervisor termination remain outside hard-real-time/crash-recovery guarantees.

- Add opt-in `type db refresh --reference-workbook` for exact ordered workbook references and private portable value-name superset metadata. Revision 5 keeps guard-only names incomplete, preserves partial type coverage, and rejects unsupported sources instead of assuming collection success proves completeness.

- Serialize generated TypeLib publication per output directory and publish generation-specific filenames, preventing competing refreshes from mixing library versions while keeping unpublished generations out of legacy fallback.

- Add reference-scoped portable VBA/Excel/Office/MSForms metadata resolution with exact library/version selection, applicable local TypeLib precedence and explicit namespace coverage. Curated metadata resolves known symbols without Excel; partial lookup misses remain inconclusive rather than proving undeclared names.

## v0.40.1

The first formally published GitHub Release in the 0.40 series supersedes the v0.40.0 GitHub Release draft. It includes all previously staged features below and the Windows reader fix. The v0.40.0 draft assets remain unchanged, but its public Git tag is available to Go version resolution.

- Update the documentation development server dependency Vite to 6.4.6 for GHSA-p4f5-76q4-ffq7 (CVE-2026-140097), affecting network-exposed development servers. This is a developer-tool dependency update, not an offline CLI runtime fix.

- Preserve Windows delete-pending status when a common-lease reader probes a releasing writer, reporting contention instead of a spurious permission error. Keep genuine ACL failures and foreign-owner cleanup protections intact. This fix is not included in the existing sealed v0.40.0 binaries.

- Preserve zero-byte Darwin evidence logs in a deterministic evidence archive during release upload. Fresh candidates for this release must pass the normal all-platform acceptance and publish the same accepted bytes with GitHub workflow provenance. The historical v0.40.0 recovery workflow must not be dispatched.

- Align Homebrew candidate CI with the macOS PR/main boundary: PRs test Intel macOS and Linux; main retains both native Mac architectures and Linux.

- Align the file-pull release gate with canonical FormSpec plus sidecar authority on both push backends, retaining marked `.frm` rejection controls and real-Excel form/code checks.

- Add a binary Homebrew tap pipeline for accepted macOS 15+ arm64/Intel and Linux x86_64 glibc 2.39+ archives. Validate native candidate installs before release and propose a tap formula only after official stable publication and public/accepted SHA256 equality; the initial empty tap remains without a formula until the first v0.40.1-or-newer release. Move detailed Unix/WSL setup from both READMEs to the documentation site.

- Update the VS Code extension's bundled semver to 7.8.6 and packaging tooling to vsce 4.1.1, removing vulnerable css-what and semver 5 dependency chains. Update the Designer test dependency ws to 8.23.2; it is not bundled. Building VSIX packages now requires Node.js 22 or later.

- Separate macOS PR validation (full Intel native acceptance plus Apple SDK arm64 cross-build without target execution) from main/daily/manual native acceptance on both architectures. Stage all platform release candidates before publication, verify native Darwin source/host/tested hashes, and publish the same accepted archive bytes with architecture-specific evidence.

- Keep Designer native checkpoint Save consistent with edits accepted during storage I/O, without publishing source until an explicit Designer Save.

- Add opt-in `xlflow new --plain` for standalone VBA projects without bundled xlflow helper modules or dependent samples/tests, including embedded workbook generation, agent dependency guidance and unchanged later explicit module installation.

- Preserve workbook extensions in private canonical UserForm compiler copies.
  Excel-backed form build/apply and canonical FormSpec push now reopen `.xlam`
  and `.xlsb` intermediates in their original format without converting the
  source workbook or changing add-in state.

- Keep portable doctor backend metadata compatible with the editor capability parser; automatic local session refresh stays quiet while explicit live operations remain guarded.

- Add native macOS 15+ arm64/Intel file workflows with Linux-equivalent defaults, structured early rejection of Windows Excel/delegation requests, execution diagnostics and Darwin Unicode/case lease keys. Add native hosted tests, CGO archives and checksum-verified installer architecture selection. Darwin binaries have ad-hoc integrity signatures without Developer ID notarization; Mac Excel-open and cross-host locks are not guaranteed.

- Classify .NET Unix create-new contention using raw EEXIST rather than Windows error codes or a racy existence probe, preserving real permission failures. Clarify how offline recovery reads owner keys/tokens from marker JSON.

- Keep shared-file create/delete races distinct from permission failures on Windows in Go and .NET, preserve partial-acquisition and preparation cleanup diagnostics, and reject FIFO workbook paths without blocking local doctor. Clarify matched-PID cleanup limits and explicit Windows recovery from WSL.

- Shared-file coordination now resolves SUBST paths to the same final volume in Go and .NET, preserves parallel session status, and reports failed marker cleanup without hiding successful publication. Local status marks Windows session state as unprobed; recovery guidance keeps retained common quarantine in place until manual process shutdown and offline token inspection.

### Breaking Change

- Upgraded Windows/WSL CLIs and the .NET bridge now coordinate shared workbook/source writes through volume-root common owner markers, in addition to native leases. Upgrade both CLIs and the bridge together; older concurrent writers are unsupported. Namespace permission errors, unsupported shared mappings and non-ASCII case aliases fail safely. Crash/uncertain tokens require deliberate offline recovery; host PIDs or timeouts never reclaim another owner's token. See the shared-file coordination guide and ADR-0080.

- Linux, WSL, and WSL-derived containers now default to local file workflows. Windows Excel delegation requires global `--wsl` or `XLFLOW_WSL=1`; use `--wsl=false` to override the environment. Migrate Excel workflows with `xlflow push --wsl`, `xlflow run Main.Run --wsl`, or `export XLFLOW_WSL=1`. `--backend excel` alone never delegates; `--wsl --backend file` runs the Windows file backend. Local file commands and doctor no longer require Windows interop. Native Windows defaults are unchanged. See #1009 and the WSL guide.

## v0.40.0 (GitHub Release draft)

The GitHub Release and its staged assets were not formally published. Its public Git tag, draft release and original assets are retained unchanged; the tagged source and staged binaries lack the Windows reader fix. Go installs can resolve the public tag independently of the GitHub Release draft: before v0.40.1 is tagged, `go install ...@latest` may select v0.40.0 and obtain that defect. Actual resolution depends on the configured module proxy and its available versions; no proxy's current `@latest` result is asserted here. The previously staged features and breaking changes are included in v0.40.1 above. Do not resume v0.40.0 GitHub Release publication.

## v0.39.1

- Updated `tree-sitter-vba` to v0.15.0 for correct logical comparison grouping
  in `Case` clauses, conditional procedure and Event attributes, and UserForm
  component references and hexadecimal resource offsets, while retaining
  consumer behavior with the newly exposed `ReDim Preserve` modifier.

- Complete source module names while typing and offer accessible constants,
  variables and Enum members after a module qualifier. Separate Call, value
  and As-type candidates, including qualified UDTs, using current editor buffers.
  Preserve Enum qualifiers and the type namespace under value shadowing, and
  keep constants without an access modifier private to their source module.

- Updated the Go patch baseline to 1.26.12 and `golang.org/x/net` to v0.64.0
  to address GO-2026-7049, GO-2026-7051, and GO-2026-7052 reported by security CI,
  together with the related Go module and licence inventory updates.
- Clarified generated `[pack.blank].code_page` comments: blank generation selects
  a fresh VBA project's encoding; later configuration edits do not change saved
  workbook encoding, and file-backend push uses the workbook's embedded code page.
- Windows package publishing now identifies the destination, target ref, and
  expected credential secret when a Git push fails, preserving the original
  error and exit status. Documented recovery from existing release artifacts.

## v0.39.0

- Native Linux `xlflow new` creates an `.xlsm` project from scratch with
  scaffold VBA embedded without Excel. Use `--code-page` to set the VBA code
  page. Windows and WSL continue to use Excel for `new`.
- The Linux installer downloads public GitHub Release assets directly, supports
  exact release tags with `--version`, and verifies checksums from the same tag.
  `--github-auth` applies only to the GitHub API fallback for older assets.
- Standalone `xlflow analyze --json` reports `analysis_outcome` as `clean`,
  `findings`, or `blocking_findings` after analysis completes. Command failures
  that prevent analysis from completing omit the field. Exit codes are unchanged.
- Scoop and WinGet publishing run in separate jobs. A package publish failure
  no longer blocks GitHub Release archives, smoke checks, or attestations.

## v0.38.0

- Native Linux can initialize projects from a supported saved `.xlsm` with
  `xlflow init` and update the work copy with `xlflow push` using the file
  backend by default. Windows and WSL use Excel by default.

- Added nine offline VBA development guides, including `linux-saved-workbook`.
  Run `xlflow docs list` to browse topics and `xlflow docs show <topic>` to read
  a guide without a project or an Excel session. The Linux quickstart and
  built-in guide cover setup and using `pack` to publish a separate `.xlsm`.

- Fixed `xlflow status --json` reporting a saved workbook during session
  recovery. It now reports `state.workbook_saved: null` when the save state is
  unknown during recovery.

- Fixed `xlflow status --json` reporting an active Excel session as closed.
  `xlflow status --json` and `xlflow session status --json` now expose the same
  Excel and workbook liveness probes.

- Added help hints for invalid flags and arguments. `xlflow --version` points
  to `xlflow version`, and file push preflight identifies the saved workbook
  operation.

- Updated Excelize to v2.11.1 to address CVE-2026-107223
  (GHSA-fq3v-74gv-27gm), reported by Dependabot alert #102.
- Updated the Go patch baseline to 1.26.11 to address GO-2026-6859 in
  `net/http`, detected during dependency security validation.

- Updated the documentation toolchain's Vite dependency to the patched 6.4.5
  release.

- Fixed file-backed `pull` to create empty source roots, allowing `pack` to
  run after pulling a workbook without UserForms.

## v0.37.0

- Fixed inactive conditional-compilation content causing VB014 and
  `analyze_failed` in lint, analyze, source preflight and LSP diagnostics.
  Added `[vba.conditional_constants]` for explicit project and target constants;
  uncertain branches remain available for conservative analysis.
  Currency comparisons preserve exact fixed-point values; unsupported rounding
  retains both candidate branches.
  Preserved GoSub label references after branch selection and excluded
  user-defined type parameters from invalid VBA275 ByVal suggestions.
  Conditional constant names reject VBA reserved identifiers, and VBA275's
  UDT exclusion respects module visibility and explicit type qualification.

- Fixed a startup completion race that could leave LSP project diagnostics
  and ByVal quick-fix evidence waiting indefinitely after an incomplete scan.

- Reduced repeated source scans in conditional-analysis preparation and
  disabled diagnostics, and indexed constant references and string-constant
  prefixes for batch analysis without changing diagnostic selection.

- Fixed `VB029` incorrectly rejecting assignments such as
  `Set Predeclared = Nothing` to class default instances declared with
  `Attribute VB_PredeclaredId = True`, including lint, source preflight and LSP
  diagnostics.
- Reduced duplicate procedure IR construction within full batch lint runs,
  retaining source and module identity checks and existing diagnostics.

- Added explicit multi-file `xlflow fix` preview and apply for the existing
  eligible rules, with per-file results and aggregate counts. Apply stages
  replacement bytes and original backups before publication, rolls back
  published files in reverse order on failure or cancellation, and reports
  retained recovery material and post-commit cleanup failures. If a source-side
  backup is untrusted, recovery can use an OS-temporary copy when
  persistence succeeds; recovery cannot be guaranteed if every persistence
  attempt fails. Multi-file apply remains best-effort and does not provide
  atomic visibility or automatic recovery after process termination.

- Added an individual opt-in VBA275 Quick Fix to change eligible private scalar
  Function parameters from ByRef to ByVal, using current diagnostic evidence
  and conservative alias/syntax checks. Bulk eligibility is unchanged.

- Added an individual VB020 Quick Fix to remove eligible unused local scalar
  declarations, preserving trailing comments and line endings. Assigned,
  ambiguous, and unsupported declarations remain unchanged.

- Updated VS Code extension packaging dependencies to address nine Dependabot
  alerts affecting MSAL Node, undici, fast-uri, and markdown-it.
- Updated the documentation toolchain's transitive nanoid dependency to fix
  an additional vulnerability reported by pnpm audit.

- Fixed Fix All edit validation ignoring request cancellation when building
  UTF-16 indexes for documents without a matching analysis snapshot.

- Added `xlflow fix` for previewing or applying one supported same-rule
  correction to one configured `.bas` or `.cls` source file, including active
  sidecar form code. Preview is the default; apply recomputes against the
  current file and publishes through a same-directory atomic replacement.

- Added document-scoped, same-rule Fix All for enabled VB044, VB080, VB084,
  and VB086 corrections, using explicit source actions and versioned editor
  transactions. Conflicting edits withhold the affected rule action.

- Added type-backed individual Quick Fixes for VB036/VB037 to insert or remove
  `Set` on unambiguous, explicitly typed variable assignments, including
  parameters and locals in same-named Property Get/Let/Set accessors.
  Withhold insertion for default-member types whose value/reference intent is ambiguous.

- Added document-local Quick Fixes for VB080 (`Let`), VB086 (`Option Base 0`),
  and VB001 (`Option Explicit`), preserving source trivia and diagnostic policy.

- Updated the Go patch baseline to 1.26.10 to address GO-2026-6809 in
  `crypto/x509`.

- Added an opt-in VB084 Quick Fix to remove redundant `Step 1` clauses while
  preserving comments and line endings, using shared diagnostic-associated
  source edits in the language server.

- Added `--preserve-designer` for template pack and file push. Code-only
  updates preserve Designer streams and storage metadata, skip equal-caption
  repair, and reject Designer changes before publication. Normal authoring
  retains its existing Caption synchronization behavior.
- Preserved document-module member attributes and source bytes across pull and
  template-pack round trips, including leading and terminal blank lines.
- Fixed Docker and Podman containers sharing a WSL2 kernel being mistaken for
  WSL hosts, allowing pure-Go saved-workbook commands to run locally without
  requiring Windows interop.

## v0.36.0

- Fixed retained TabStrip observations incorrectly blocking authored tab removal
  when the historical selection has no captured tab collection.

- Expanded the bundled agent skill's UserForm guidance with a generated property
  contract, field/value and applicability guidance, and complete authoring
  examples. Documentation checks detect stale contract metadata.

- Fixed UserForm file projections and Excel snapshots to emit authored values
  once instead of duplicating them under `observed`. Genuine Page geometry and
  form outer/inside measurements remain captured; existing YAML/YML/JSON
  observations are preserved by source edits and are never promoted to authored
  values.
- Added a collapsed-by-default UserForm Designer Problems panel with a current
  issue count, structured warning details, source navigation, keyboard support,
  and Escape handling. Actionable validation and edit errors remain inline.

- Fixed UserForm image replacement pickers invalidating the selected picture
  when cancelled or when the replacement fails validation.

- Updated UserForm Designer SpinButton previews with two raised arrow buttons
  that fill the control and follow its horizontal or vertical proportions.

- Updated UserForm Designer ScrollBar previews with end arrows, a classic track
  and raised thumb, following the control's horizontal or vertical proportions.

- Fixed the missing UserForm Designer Undo icon by using a glyph included in
  the extension's bundled icon font.

- Fixed UserForm Designer double-click event navigation after native pointer
  capture retargeted clicks to the viewport.

- Added UserForm Designer event navigation: double-click opens or creates the
  default event, and an event picker offers VBE-verified declarations. Code
  edits respect sidecar/frm mode and remain separate from Designer draft history.

- Added a FormSpec editor context command to open Designer, native Undo/Redo
  toolbar buttons, and Backspace deletion with existing subtree confirmation.
- FormSpecs in the standard `src/forms/specs` directory now open in the VS Code
  UserForm Designer by default; YAML and JSON files outside that directory keep
  the text editor by default. FormSpecs under a configured nonstandard forms
  root remain available through **Reopen Editor With...**.
- Added individual and all-form builds from the VS Code UserForms sidebar,
  with explicit source saving, overwrite confirmation and session-backed builds.

- Simplified UserForm Designer property inputs by removing type and null
  selectors. Existing absent/null fields remain unchanged until a concrete edit;
  false, zero and empty strings remain valid, and FormSpec/API null support is
  unchanged.

- Fixed Designer previews incorrectly inheriting Form/Frame ForeColor or Font
  settings into existing child controls without their own authored settings.

- UserForm Color editors now provide a 48-color palette and metadata-backed
  system-color swatches alongside direct RGB/OLE input.

- `pack` now shows individual input errors and remediation in normal output;
  blank-project encoding failures include a copyable `xlflow.toml` example.

- Added opt-in typed UserForm property editors for partial Font, RGB/system/OLE
  Color, Image BMP/JPEG assets and single-target Position. Modal and Canvas
  previews stay outside draft history until OK; stale input remains visible
  with confirmation disabled. Image imports occur only on confirmation and
  retain content-addressed assets for Undo/Redo. Go/LSP metadata remains the
  authority, with scalar-client compatibility and edited-property-only legacy
  migration.

- UserForm Designer property names stay English regardless of the UI language.

- Refined the VS Code UserForm Designer with a compact contextual toolbar,
  grouped Toolbox, two-column Property Grid, Properties/Structure/Tab order
  tabs, independently scrolling panes, and compact layouts below 900 px.
  Structure selects nested and overlapping controls without changing source
  hierarchy.

- New Toolbox MultiPages start with two Pages and select the first; new
  TabStrips start with two tabs and select the first. MultiPage and both Pages
  are created as one undoable edit, while existing authored empty collections
  remain unchanged.

- Fixed UserForm Designer explicit Save incorrectly reporting source conflicts
  after multiline CRLF edits or VS Code save-time formatting.

- Added deferred-save editing to the UserForm Designer with URI-keyed drafts,
  LSP validation, native Undo/Redo, and explicit handling for text-editor
  conflicts. VS Code Save, Save All, menu Save, and AutoSave checkpoint drafts
  in extension storage without writing YAML/YML/JSON. The Designer Save button
  and scoped Ctrl+S/Cmd+S command explicitly publish the validated draft;
  the source-not-applied badge is independent from the native tab dirty dot.

- Added UserForm Designer form-edge and corner resizing with client-size
  source updates, zoom/grid snapping, child bounds and one-step Undo/Redo.

- Unified unreleased UserForm authoring around `form.width` / `form.height`
  client-area dimensions in points, shared pure-Go compilation and template
  resizing. Removed the `form.build` authoring aliases and separated observed
  Excel dimensions from authoring intent.
- Added `pack --check` without artifact publication and actionable VBA project
  encoding diagnostics. New and imported projects record their workbook's VBA
  codepage for subsequent blank packing while source files remain UTF-8.

- Fixed Excel-backed FormSpec build/apply rejecting fractional control geometry
  by reflecting the shared compiler's persisted HIMETRIC coordinates instead of
  independently writing and comparing Designer properties.

- Fixed UserForm Designer control-interior clicks and subsequent drags losing
  selection because leaf controls intercepted clicks as blank containers.

- Added UserForm Designer sibling multi-selection and group movement,
  alignment/distribution, anchor sizing, z-order, shared in-memory Cut/Copy/Paste
  and Duplicate, and parent-local tab-order editing. YAML/YML/JSON edits
  preserve authored source values and use one native Undo step per action.

- Added visual MultiPage/Page and TabStrip editing to the UserForm Designer,
  including Page/tab collection operations, metadata-driven properties, active
  Page navigation and control placement/reparenting. Source-preserving YAML/JSON
  edits retain selection identity and native Undo/Redo; independent
  `userFormPageEdit` and `userFormTabEdit` LSP capabilities protect older servers.

- Added Frame-aware UserForm Designer placement and drag reparenting, with
  destination previews, parent-relative coordinate conversion and clickable
  hierarchy breadcrumbs. YAML/JSON parent edits preserve source and use one
  native Undo/Redo transaction; a separate LSP capability protects older servers.

- Updated the Go patch baseline to 1.26.9 to include standard-library security
  fixes detected by the CI vulnerability scan.

- Added the UserForm Designer Toolbox and structural control editing for
  click-to-place root controls, immediate leaf deletion, and confirmed subtree
  deletion. YAML/JSON source-preserving add/remove uses a separate LSP
  capability with stale-document guards and native undo/redo.
  Canvas Delete ignores focused Page-tab buttons, and Designer insertion
  rejects custom ProgIDs on built-in control types.

- Added a metadata-driven UserForm Property Grid for form/control scalar edits
  in YAML/YML/JSON. The running LSP supplies field contracts and authored
  presence/value states separately from preview defaults. Edits preserve source
  formatting, validate canonically and use native VS Code undo/redo; explicit
  optional null is supported without property deletion. Older servers retain
  their advertised preview/geometry support through a separate capability.
  Designer edit results are retained across panel visibility changes to
  release pending edits when the panel is shown again.
  Property-only server capabilities are accepted independently of geometry,
  and numeric metadata/input guards prevent silent precision loss.
  Form drafts remain separate from controls with ID `form`; custom ProgID
  controls retain common property edits, and lossy numeric operation payloads
  are rejected before either source writer runs.

- Added interactive VS Code UserForm selection, move, eight-direction resize,
  keyboard movement, grid snapping, and zoom. YAML/YML and JSON geometry edits
  preserve source formatting and participate in native VS Code undo/redo.
  Layout interactions remain inside parent content bounds and protect children
  when shrinking Frame/MultiPage containers.
- Added an optional VS Code UserForm Designer for canonical FormSpecs
  under the configured forms root. It previews the current TextDocument through
  xlflow LSP and retains the last valid rendering while the source is invalid.
  The preview UI is localized and prefers measured client dimensions and
  explicit ComboBox values; Page selection follows compiler sibling ordering.
- Added a host-neutral Go FormSpec semantic edit engine with eight operations,
  atomic validation, structured diagnostics, and localized YAML source edits.
  It follows `ParseFormSpec`: authored control IDs are required (`UFV004`),
  with no implicit-ID editing; writer-specific constraints remain downstream.

## v0.35.0

- Updated the bundled agent skill for canonical UserForm development, Image
  assets, saved-file push, template/blank pack, and source-only architecture
  discovery, with backend-specific authority and verification guidance.
- Fixed CLI source preflight to classify referenced picture assets before VBA
  encoding checks, including images with `.bas`, `.cls`, and `.frm` suffixes.
  Case-sensitive hosts retain distinct picture and code-sidecar paths, and
  nested forms under `Assets/` remain separate from reserved `assets/` files.
  Canonical inventories also exclude referenced pictures from standard,
  class and document module roots; file push retains loose modules under a
  case-distinct `Code/` directory and fingerprints their changes.
- Expanded pure-Go UserForm persistence verification across the committed
  Excel-authored control, Frame, MultiPage, and empty-page fixtures. Linux CI
  now runs dedicated fuzz jobs for nested CFB traversal, FormControl, Site, and
  control property records, and compiler coverage includes a 512-control form.
- Fixed pure-Go UserForm projection to omit persisted control properties that
  the control's FormSpec contract does not support. This keeps MultiPage
  file-pull snapshots valid for subsequent pure-Go generation.
  Non-empty unsupported captions remain visible in snapshot warnings instead
  of being silently hidden.

- Added Excel bridge support for `MultiPage` Pages and independent `TabStrip`
  tabs in UserForm snapshots and writes. Page hierarchies, tab metadata, and
  logical `selected_index` are preserved; authored pages replace defaults
  exactly, explicit empty tab arrays clear the collection, and omitted tab
  collections remain unspecified during edits.

- Added pure-Go Frame generation with nested Frames and common controls.
  Canonical template specs can add, remove, replace, reparent and reorder
  supported controls while retaining unchanged Designer persistence data.
  Removed containers leave no orphan storages; unsupported bookkeeping
  rejects the whole operation before artifact publication.
  Added/replaced controls with omitted TabIndex use an unused sibling value
  while retaining existing and explicit tab order values.

- Added source-only `xlflow architecture` with a versioned JSON report of
  modules, entry points, dependencies, cycles, reachability, hotspots, mutable
  state, effects, and uncertainty. Module/path display filters retain full
  project resolution and global ranks; reporting does not enforce diagnostic
  or metrics thresholds.

- Added canonical UserForm Designer generation and supported property updates
  to template `pack`, with no `.frx` requirement. Omitted properties retain
  template values; `[pack].userform_topology = "source"` explicitly enables
  form removal, including the last form. Whole-project read-back validation
  precedes atomic publication, and unsupported generation/edit operations
  report specific capability errors without launching Excel.
  Form Caption is synchronized with VBFrame so runtime instances match the
  Designer; root captions unrepresentable in the project code page fail
  explicitly while control captions and values retain Unicode support.

- Added first-UserForm Microsoft Forms reference creation and pure-Go
  `pack --blank` generation from canonical UserForm specs and code. Empty
  forms and eleven common controls need no `.frx` or Excel at build time.
  Existing Forms and unrelated reference records remain byte-preserved.

- Added the internal pure-Go generation foundation for new empty UserForms
  and eleven common MSForms controls, with validated Designer streams,
  generated code-behind attributes, and project addition using an existing
  Microsoft Forms reference. FormSpec now supports explicit client dimensions
  through `form.build.clientWidth` / `clientHeight`; Excel-backed form build
  rejects these inputs before mutation, including direct bridge requests.
  CONTROL reference admission checks the original TypeLib GUID instead of
  trusting twiddled LIBIDs.

- Added an internal pure-Go compiler for supported FormSpec edits to existing
  UserForm Designer records, with atomic failure, structured edit errors,
  deterministic size/mask bookkeeping, and preservation of untouched binary
  data. Invalid coordinate systems and stale legacy captions when explicit
  build captions are introduced are rejected before mutation.
- Added lossless pure-Go MS-OFORMS serialization for existing UserForms.
  Parsed Designer subtrees now have explicit VBA-project ownership instead of
  remaining generic opaque streams; simple, nested Frame/MultiPage, unknown,
  resource, padding, code-page text, and storage metadata bytes are replayed
  unchanged. Corrupt size/count bookkeeping and unsupported model mutation
  fail before `vbaProject.bin` publication.
- Added `xlflow push --backend file`, a pure-Go saved-workbook push for
  `.xlsm` that rebuilds `xl/vbaProject.bin` from the tracked source tree and
  atomically replaces the workbook without Excel, COM, VBIDE, or the bridge.
  It supports Linux, containers, CI, WSL, and remote agents; refuses to run
  while the workbook is open or owned by a recorded session. It now uses
  canonical FormSpecs to add supported forms, apply Designer edits, and embed
  bounded BMP/JPEG assets on Image controls. Omitted forms and omitted
  pictures preserve template state; file push has template-authoritative form
  topology independently of `[pack].userform_topology`. Its changed-only
  fingerprint includes FormSpecs and referenced asset bytes and skips only
  when the recorded backend covered the same effective inputs. A successful file push reports
  `push.backend="file"`, `vbe_validation="not_performed"`, and warning
  `vbe_validation_skipped` because no VBE compile ran. Capabilities schema v3
  now advertises `push` backends (`default_backend="excel"`, `file` with
  `requires_excel=false`), and backup metadata records the producing backend.
- Added pure-Go UserForm extraction to `pull --backend file` for sidecar
  projects. Saved MS-OFORMS Designer state is published as canonical YAML with
  code-behind sidecars and supported content-addressed picture assets in the
  same rollback-capable source publication as ordinary modules; closed
  supported UserForm workbooks now use the file backend in auto mode without
  launching Excel. The compatibility-artifact marker blocks `.frm`-authority
  imports, while canonical FormSpec plus sidecar file push ignores stale
  compatibility artifacts. Pulled assets are retained and are not
  automatically garbage-collected.
- Added a pure-Go projection from lossless MS-OFORMS UserForm state to the
  canonical `xlflow.userform` specification. Common controls, nested parent
  relationships, point-based geometry, captions, values, tab order, and
  visibility state are projected deterministically; unsupported valid state
  (including unmodeled site bindings, flag state, nested-container resources,
  and TabStrip selection) is retained in the binary model and reported through
  stable snapshot warnings. The shared FormSpec model and editor intelligence
  now live under the host-neutral VBA UserForm package.
- Expanded generated TypeLib coverage with DAO/ACE DAO, MSXML, WinHTTP, Word,
  PowerPoint, Access, Windows Script Host, WMI Scripting, and VBScript RegExp.
  TypeLib registry versions now use hexadecimal COM semantics, cross-library
  type references retain their owning library qualifier, and catalog revision
  4 automatically migrates older generated databases without tying refreshes
  to every xlflow version change.
- Added a lossless pure-Go MS-OFORMS reader for existing UserForm designer
  storages. It decodes code-page-aware properties and TextProps, reconstructs
  nested container ownership, preserves opaque and raw persistence bytes, and
  fails deterministically on inconsistent `f`/`o` lengths, site counts, or
  child storages without requiring Excel, COM, or VBIDE.

## v0.34.0

- Changed `xlflow pull` to default to `--backend auto`: closed, supported
  `.xlsm` workbooks use the pure-Go backend, while live/open workbooks,
  UserForms, and unsupported file-backend formats safely use Excel. Structured
  output now reports the actual backend, selection mode, reason, and source
  authority; capabilities schema v3 describes the dynamic default.
- Preserved CFB storage directory metadata across pure-Go VBA project
  rewrites, including root and empty storages, CLSIDs, state bits, and raw
  FILETIME values. Existing nested UserForm Frame and MultiPage container
  metadata now survives `pack` instead of being zeroed.
- Hardened `pull --backend file` with cross-platform source-tree leases,
  shared Go/.NET normalization fixtures, stronger publication rollback tests,
  explicit non-crash-safe whole-tree semantics, and a repeatable real-Excel
  file-pull-to-pack release gate.
- Added `xlflow pull --backend file`, a pure-Go saved-`.xlsm` VBA extraction
  path for standard, class, and document modules. It reports explicit
  saved-workbook authority, publishes source transactionally, preserves the
  forms tree, rejects UserForms before mutation, and never falls back to Excel.
  Capabilities schema v2 now publishes the default backend and per-backend
  Excel requirements while the VS Code extension remains compatible with v1.

- Hardened `xlflow pack` signed-project rejection to inspect OOXML VBA
  signature relationships and content types before replacing
  `xl/vbaProject.bin`. Legacy, Agile, and V3 package signatures now return
  `pack_signed_project` without creating or replacing the output artifact;
  CFB signature-stream detection remains in place as defense in depth.
- Graduated `xlflow pack` to a stable, pure-Go, cross-platform artifact path.
  `--experimental` is no longer required, successful JSON no longer emits
  `pack.experimental`, and the first stable release accepts the old flag only
  as a hidden deprecated no-op. The permanent
  `pack.backend = "pure-go"` / `pack.vbe_validation = "not_performed"`
  boundary remains explicit. The Windows release gate now covers component
  topology, multiple document modules, non-ASCII source and names, preserved
  nested UserForm/`.frx` state, project references, and real Excel compile/run
  sentinels.
- Added `xlflow pack --blank` to create a fresh one-sheet `.xlsm`
  without a workbook template. The profile fixes document topology to
  `ThisWorkbook` plus `Sheet1`, authors a fresh source-only VBA project with
  deterministic Office references, supports configurable `[pack.blank]`
  `code_page`, reports `pack.base = "blank"`, and rejects UserForms with
  `pack_blank_userform_unsupported`. Fresh projects always emit the canonical
  MS-OVBA LCID `0x00000409`; the removed `pack.blank.lcid` key fails clearly.
  The Windows release gate now checks CP932 Japanese content, unbroken VBA,
  Excel, stdole, and Office references, concurrent execution of two generated
  workbooks, and project-to-project references after resolving the shared
  default `VBAProject` name.
- Hardened `xlflow pack` VBA container handling: CFB v3 and v4
  templates now retain their original major version, large containers emit
  DIFAT sectors beyond the 109 header entries, and malformed allocation chains,
  directory graphs, compressed chunks, and `dir` records fail loudly. OVBA
  decompression is capped at 64 MiB per stream, with native fuzz targets for
  the CFB, OVBA, and complete `vbaProject.bin` readers.
- Hardened `xlflow pack` for non-ASCII VBA components: module and
  stream names are now serialized in the project code page with matching
  UTF-16 records, code pages 874, 932, 936, 949, 950, 1250-1258, and 65001 are
  supported explicitly, and names the code page cannot represent fail loudly
  instead of producing mojibake. Module doc string, help context, read-only
  and private flags, stream name, module type, and unrecognized module records
  are preserved across read/write/read; new components get deterministic
  default metadata.
- Added the shared managed-source encoding preflight to `xlflow
pack`. All `.bas`, `.cls`, and `.frm` source, including UserForm designer and
  sidecar code, must be UTF-8 without BOM before source planning or
  `vbaProject.bin` generation; failures now return the standard
  `source_encoding_invalid` diagnostics and remediation suggestions. Pack
  preflight uses the same separator normalization and external absolute-root
  support as pack source inventory.
- Hardened `xlflow pack` output publication: the artifact is
  staged as a temporary sibling file, structurally validated, and installed
  with an atomic create/replace so a failed or interrupted pack cannot corrupt
  a previously valid output. `--out` now compares canonical filesystem
  identity and rejects destinations that alias the template or configured
  workbook through symlinks, junctions, or hard links. Existing output
  symlinks publish through their referent, Unix replacements preserve file
  permissions, and validation reads the VBA payload to verify its ZIP CRC.
  Locked destinations fail with the new `pack_output_busy` error, non-atomic
  publication with
  `pack_output_replace_failed`, and successful JSON reports
  `output.replaced_existing`, `output.publication`, and
  `output.temporary_cleanup`.
- Added deterministic read-only source planning to `xlflow pack`: `build` and `pack` now share strict source-tree discovery, while `pack` deliberately ignores `[build].exclude`; pack validates configured roots, extensions, names, UserForm artifacts, source/template identity, and topology before mutation, then applies an explicit authority/action plan in stable order.
- Extended `xlflow pack` so the source tree is authoritative for
  standard and class module topology. Packed projects can now add, remove, and
  rename those components while keeping `PROJECT`, `PROJECTMODULES`, and VBA
  module streams consistent; document-module and UserForm topology remains
  bound to the workbook template.

## v0.33.0

- The generated `xlflow.toml` now lists every opt-in lint and analyzer rule
  as a commented suggestion with its diagnostic ID, including the opt-in
  rules of the `VB067`-`VB092` and `VBA253`-`VBA282` families, and documents the
  mutually exclusive `VB084`/`VB085` and `VBA273`/`VBA277` pairs.
- Enabled `VBA276` and `VBA283` by default after reviewing real-world
  diagnostics across four and five projects, respectively. Fixed `VBA265`
  removal advice and `VBA273`/`VBA275` passing advice for `AddressOf`
  callback signatures.
- Added opt-in `VB067`-`VB092` VBA maintainability diagnostics for empty
  structures, legacy syntax, and redundant or project-policy syntax. Each
  rule is independently configurable in `[lint]` and available in LSP;
  `Stop` is a warning and the other new rules are informational. The updated
  `tree-sitter-vba` v0.14.5 parser recognizes VBE-accepted `Global`, `Let`,
  `Error`, and `On Local Error` forms.
  Conditional procedure bodies, numeric labels, and calls to locally declared
  type-suffixed functions are covered by their respective inspections.
- Added opt-in `VBA283` warnings for ineffective `IsMissing` calls that do not
  pass a direct Optional Variant parameter from the containing procedure.
  Explicit defaults on Variant parameters remain valid. Parentheses around an
  eligible parameter are transparent; shadowed or unresolved calls remain
  silent. The rule is available in batch, realtime, and LSP analysis and is
  disabled by default.
- Updated the `tree-sitter-vba` parser dependency to v0.14.4 so indexed or
  call-shaped targets such as `Input #1, arr(0)` and
  `Line Input #1, p.Items(0)` parse as file-I/O statements instead of being
  lost to parser recovery.
- Added opt-in `VBA273`-`VBA277` parameter-passing diagnostics for implicit
  `ByRef`, assignments to effective `ByVal` parameters, `ByRef` parameters
  that can be `ByVal`, misleading `ByRef` on Property Let/Set value
  parameters, and redundant explicit `ByRef`. The mutation analysis
  propagates project-local positional and named `ByRef` calls conservatively,
  and configuration rejects enabling the mutually exclusive `VBA273` and
  `VBA277` style policies together. All five rules are available in batch,
  realtime, and LSP analysis and remain disabled by default.
- Added opt-in `VBA278` through `VBA282` warning diagnostics for VBA
  class and interface public-API hazards: `VBA278` reports public
  object-module member names containing underscores that collide with
  `<Interface>_<Member>` and `<Object>_<Event>` naming; `VBA279` reports
  non-Private `Enum` declarations inside document modules; `VBA280`
  reports public-facing `Property Let`/`Set` members without a matching
  `Property Get`; `VBA281` reports public members matching a verified
  implemented interface binding and explicitly `Public` event handlers;
  and `VBA282` reports self-name references inside modules with a
  predeclared default instance. Each rule is configurable with
  `detect_public_member_underscore_names`,
  `detect_document_module_public_enum`, `detect_write_only_property`,
  `detect_public_interface_event_members`, and
  `detect_predeclared_instance_access`, and is available in batch,
  realtime, and LSP analysis.
- Added opt-in `VBA270` warning diagnostics for worksheet-visible `Function`
  declarations in standard modules whose names parse as valid A1 or absolute
  R1C1 Excel cell references, so worksheet formulas resolve the cell instead
  of calling the UDF. `Private`/`Friend` members, non-`Function` procedures,
  `Option Private Module` files, and non-standard modules are excluded. The
  rule is configurable with `detect_udf_cell_reference_names` and is
  available in batch, realtime, and LSP analysis.
- Added opt-in `VBA271` and `VBA272` `Option Base` consistency diagnostics.
  `VBA271` warns on `ParamArray` parameters inside a module declaring
  `Option Base 1`, and `VBA272` warns on explicitly qualified
  `VBA.Array(...)` calls in the same modules; both constructs stay
  zero-based regardless of `Option Base`. Unqualified `Array(...)` honors
  `Option Base` and is not reported. The rules use
  `detect_option_base_paramarray_inconsistency` and
  `detect_option_base_array_inconsistency` and run in batch, realtime,
  and LSP analysis.
- Added opt-in Excel semantic inspections: batch-only `VBA260` warns when an
  authoritative workbook catalog can replace `ThisWorkbook.Worksheets("name")`
  with a stable worksheet CodeName; `VBA261` reports generated-TypeLib
  worksheet-function members dispatched through `Excel.Application`; and
  `VBA262` warns on bare Excel host bracket expressions such as `[A1]` in
  batch, realtime, and LSP analysis. The rules use
  `detect_worksheet_string_access`,
  `detect_application_worksheet_function_dispatch`, and
  `detect_host_bracket_expressions`.
- Added opt-in `VBA265`–`VBA269` diagnostics for broader unused-declaration
  analysis: unused private-procedure parameters (`detect_unused_parameters`),
  unreferenced `Private Const` declarations
  (`detect_unused_private_constants`), never-accessed `Private Type` members
  (`detect_unused_udt_members`), local scalar variables that are read but
  never assigned (`detect_never_assigned_variables`), and scalar variables
  read before a guaranteed assignment (`detect_unassigned_variable_usage`).
  All five run in batch, realtime, and LSP analysis.
- Extended `VB021` unused-procedure analysis to report unreachable `Friend`
  procedures and `Public` procedures inside host-hidden (`Option Private
Module`, non-`VB_Exposed`) modules.
- Added opt-in `VBA257` warning and `VBA258` information diagnostics for
  discarded `Function`/`Property Get` return values. `VBA257` reports
  standalone call statements that drop a resolved return value in batch,
  realtime, and LSP analysis; `VBA258` reports `Private`/`Friend` procedures
  whose every resolved call site discards the result in batch analysis. They
  use `detect_discarded_function_return` and
  `detect_function_return_always_discarded`.
- Added opt-in `VBA259` warning diagnostics for `Select Case` items and
  `Case Else` branches that can never execute because earlier `Case` items
  already cover every matching selector value. The rule is configurable with
  `detect_unreachable_select_case` and is available in batch, realtime, and
  LSP analysis.
- Added opt-in `VBA256` warning diagnostics for procedure-local scalar
  assignments whose values are overwritten or never observed before procedure
  exit. The rule is configurable with `detect_dead_stores` and is available in
  batch, realtime, and LSP analysis.
- Fixed `VBA256` false positives for Access object locals, function-return
  assignments in compound expressions, local values used across
  conditional-compilation branches, comparison operands inside assignment
  values, and locals passed to recovered parenthesis-free calls (for example
  a `With`-member first argument); the procedure-IR fix also removes
  `VBA220` false positives caused by a comparison operand overwriting the
  assignment target. Corpus review materialization now explicitly enables
  the rule without changing production defaults.
- Fixed `push --fast`/`push --changed-only` skipping the workbook import in a
  fresh managed session. The push state cache in `.xlflow/state/push.json` now
  records where the source was delivered (the managed-session identity, or the
  saved workbook file stamp), and the fast-path skip only applies when the
  current push target matches that delivery record. A newly started session no
  longer inherits a stale skip decision from a previous session's unsaved push.
- Fixed a one-column offset in `VBA243`, `VBA244`, `VBA248`, `VBA256`, and
  `VBA257` diagnostics (and the `VBA244` call-cycle context positions) so
  findings point at the start of the reported statement or call expression.

## v0.32.2

- Fixed `xlflow fmt` producing wrong `Next` indentation for `For`/`For Each`
  loops nested directly inside multiline `If` branches, which made a following
  `xlflow push` fail preflight with a false `VB014` at line 1. The bundled
  tree-sitter-vba parser (v0.14.2) now assigns each loop's own `Next`
  terminator to the correct `for_statement`, so formatted source keeps its
  valid nesting and `lint`/`push` no longer report the spurious parse error.
- Defined the filesystem-free `AnalyzeProject` diagnostic boundary. In-memory
  analysis now uses only caller-supplied source and virtual-project metadata,
  ignores host UserForm/FRX/workspace artifacts, and emits structured
  `analysis_capability_unavailable` warnings when `VBA220` lacks complete
  UserForm control metadata. Filesystem-backed CLI analysis retains its
  existing sidecar and FRX behavior.
- Added explicit TypeDB capability injection for in-memory analysis. Browser and
  embedded callers can use the embedded built-in database without runtime
  `~/.xlflow/typelib` discovery, while filesystem-backed CLI/LSP analysis keeps
  generated TypeLib support and completeness-aware fail-open diagnostics.
- Fixed filesystem-backed batch and standalone realtime analysis to validate the
  generated TypeLib manifest generator version when running build metadata is
  available. Stale databases retain positive type resolution but fail open for
  completeness-dependent absence diagnostics; callers without build metadata
  retain the existing compatibility behavior.
- Added opt-in high-precision `VBA253` warnings for known implicit,
  indexed, and recursive VBA default-member access in batch, realtime, and LSP
  analysis. The rule is configurable with
  `detect_implicit_default_member_access`.
- Added opt-in `VBA254` and `VBA255` information diagnostics for unresolved or
  late-bound default-member access and bang notation. They use
  `detect_unbound_default_member_access` and `detect_bang_notation`, and expose
  additive `default_member` JSON context without changing existing finding
  fields.
- Extended `VBA249` deterministic runtime-error diagnostics to cover complete
  default-member failures and cycles, while retaining `VBA202` ownership of
  proven object-use-before-`Set`/`Nothing` cases.

## v0.32.1

- Fixed `pull` -> `push` round-trips for worksheet and `ThisWorkbook` document
  modules so Excel's synthetic trailing blank line is not accumulated in source.
- Fixed false-positive `VBA202` findings for MSXML `DOMDocument.createElement`
  results that are assigned before accessing the created element.
- Improved `VBA220` UserForm event classification to use complete designer and
  `WithEvents` metadata, failing open when the metadata is incomplete or
  ambiguous.

- Added default-enabled `VBA250` runtime-safety warnings for `Worksheet.Select`
  and `Range.Select` calls whose required active workbook or worksheet state is
  not proven within the procedure. The rule is warning-level, non-blocking,
  realtime-capable, inline-suppressible, and configurable with
  `detect_unsafe_select_operations`.

- Added default-enabled `VBA251` reliability warnings for typed Excel `Match`,
  `VLookup`, and `HLookup` calls that omit their match-mode argument and rely on
  Excel's approximate-match default. The rule is warning-level, non-blocking,
  realtime-capable, inline-suppressible, high-precision, and configurable with
  `detect_implicit_approximate_lookups`.

- Added default-enabled `VBA252` correctness warnings for typed
  `Excel.WorksheetFunction` member calls that are absent from the complete
  generated TypeLib member set. The rule is warning-level, non-blocking,
  realtime-capable, inline-suppressible, high-precision, and configurable with
  `detect_unavailable_worksheet_function_members`.

## v0.32.0

- Added `xlflow encoding check` and explicit `xlflow encoding convert --from cp932` commands. Managed `.bas`, `.cls`, and `.frm` source is now validated as UTF-8 without BOM before parsing, linting, analysis, and Excel-backed preflight; invalid input returns a structured `source_encoding_invalid` error without implicit conversion.

- Added actionable `Next:` suggestions to human-readable failures. Eligible source-encoding failures now point agents to `encoding convert --from cp932`, while BOM and invalid CP932 input retain safe manual-correction guidance.
- Fixed a false-positive `VBA228` diagnostic for the VBE-accepted low-level
  ByRef array reinterpretation used by SafeArray pointer access. Local
  user-defined-type arrays passed to pointer-sized intrinsic arrays are now
  excluded structurally, while non-pointer array mismatches remain errors.

- Updated the `tree-sitter-vba` parser dependency to v0.14.1 and adapted VBA
  declaration handling to its new `bang_identifier` node shape. The parser now
  accepts comparison expressions such as `Case object Is Nothing`.

- Fixed static-analysis edge cases around numeric `.Show` property assignments,
  multiline `With Application.FileDialog(...): .Show` flows, and known-true
  conditional-compilation branches so disabled code no longer leaks findings
  while actual file-picker boundaries remain visible.

- Fixed duplicate `VB045` arity diagnostics for one parenthesized argument,
  enforced the VBE-confirmed statement/function arities of `Seek`, and stopped
  treating `True` as a safe `Byte` recovery assignment because VBA represents
  it as `-1`.

- Fixed false-positive `VB045` diagnostics when an unqualified call resolves to
  a same-named `Private` procedure in the current class or module. The resolver
  now gives the current module lexical priority and retains same-named Public
  standard-module procedures only as a fallback. Conditional local candidates
  remain uncertain so signature-based diagnostics fail open when the active
  compilation configuration is unknown.

- Prevented project-object false-positive fixes from regressing giant-project
  analysis by caching file-level constant environments, indexing object-summary
  lookups, and limiting module-object flow state to participating procedures;
  diagnostic output remains unchanged.

- Fixed false-positive `VBA214` findings for a single checked compatibility
  probe that assigns a `CStr(Variant)` value to a property or reads a nested
  object property before immediately inspecting and clearing `Err`.

- Fixed `analyze` performance regressions on giant VBA modules by restricting
  module-array invalidation CFG work to relevant effect participants and
  reusing indexed call/procedure lookups; conservative array diagnostics remain
  unchanged.

- Reduced shared analyzer allocation churn by avoiding unused semantic-state
  result snapshots, reusing normalized integer-constant environments, and
  compacting CFG dominator intersections; diagnostic and JSON/LSP output remain
  unchanged.

- Changed `lint`, `analyze`, and the diagnostic portion of `check` to return
  exit code `0` when all source diagnostics are warnings or information;
  error-level, unknown, or empty-severity diagnostics continue to return
  validation exit code `1`.

## v0.31.2

- Fixed false-positive `VBA229` findings for early-bound Outlook COM types such
  as `Outlook.Application` and `Outlook.MailItem`. The embedded COM database
  now includes a practical Outlook surface, and
  `xlflow type db refresh --library outlook` (or `--library all`) can import
  the installed Outlook TypeLib for broader coverage.

- Fixed false-positive VBA diagnostics for `Application.Min`/`Application.Max`
  and decimal literals in multiline `WorksheetFunction` calls.

- Updated the `tree-sitter-vba` parser dependency to v0.13.0. Print-family
  output lists now support trailing `;` / `,` controls and explicit `Write #`
  statements; call extraction and linting ignore `char_position` nodes while
  preserving semantic output values and existing diagnostic contracts.

- Removed ineffective `VBA227` inline suppressions from scaffolded `XlflowAssert`,
  `XlflowUI`, and `XlflowDebug` helpers so `xlflow analyze` no longer reports
  `unused_inline_suppression` warnings for new projects or installed helper modules.

- Fixed false-positive `VBA249` array-unallocated findings for indexed uses that
  follow a branch-local `ReDim` inside straight-line `Select Case` clauses.

- Fixed false-positive `VBA227` bound findings after the established VBA
  `(Not array) = -1 Then Err.Raise` empty-array guard on a normal path.

- Fixed false-positive `VBA227` element findings for Dictionary `Keys`/`Items`
  snapshots guarded by `Count`, a successful `UBound(Keys)` query, or a
  source-proven non-empty `CreateLookupDict` member.

- Fixed `VBA227` array-return analysis from treating the false branch of a
  negative-only count guard such as `count < 0` as proof of a non-empty array.

- Fixed false-positive `VBA227` element findings after documented Variant array
  property returns with a direct non-empty `ReDim`. The summary solver now
  carries the VBE-confirmed Variant allocation only within documented return
  inference and keeps `ReDim Preserve`-only empty-input paths conservative.

- Refined `VBA227` for documented array returns that may be unallocated on empty
  input but have a consistent known lower bound when allocated: retain the
  possible `UBound` failure while suppressing only the guarded loop-body access.

## v0.31.1

- Kept LSP completion, signature help, hover, and definition responsive while
  Full diagnostics and workspace semantic indexing run. Analysis now uses a
  bounded priority budget with interactive capacity, prompt cancellation of
  obsolete semantic work, and opt-in wait/worker telemetry without changing
  diagnostic or symbol ordering.

- Fixed Full LSP diagnostics stalling indefinitely on giant VBA modules. The
  editor path now reuses the open-document expression index, prepares Excel
  helper summaries and project constants once per revision, and analyzes large
  procedure sets with the same bounded parallelism as batch analysis while
  preserving diagnostic ordering and cancellation.

- Kept LSP document changes responsive while diagnostics read the previous
  revision. `didChange` now attempts incremental parsing only when the old tree
  and parsed snapshot are immediately available; otherwise it publishes the
  new immutable revision and defers its full parse.

- Fixed automatic LSP code actions blocking hover, completion, and document
  updates on large VBA files. Disabled VB044 fixes skip analysis; enabled fixes
  scan only their rule with existing inline suppressions. Code actions now use
  a bounded, cancellable worker and discard edits for obsolete documents.

- Reduced VS Code language-intelligence startup latency by starting the LSP
  without a blocking CLI availability preflight, running project and UI detail
  refreshes asynchronously, and adding opt-in end-to-end startup/readiness
  correlation for the first usable hover, definition, and completion results.

- Prioritized initial VBA declaration indexing for active/open documents and
  uniquely identified direct module dependencies with a bounded P0/P1/P2
  queue. Open-document overlays can skip redundant disk declaration work, and
  VS Code reports active-document changes without changing LSP result or
  completeness semantics. Added opt-in priority scheduling counters,
  readiness timings, and a giant-module startup benchmark.

- Reduced interactive VBA LSP latency by adding snapshot-scoped declaration
  indexes for hover, definition, completion, and signature help. Interactive
  lookups now reuse immutable procedure catalogs, avoid procedure IR/CFG and
  full-document symbol extraction on the normal path, preserve open-document
  overlays, and expose opt-in cold/warm performance counters and benchmarks.

- Reduced LSP project preparation invalidation for ordinary editor revisions.
  Resolution indexes and per-document overlays now use semantic dependency
  fingerprints, constants are reused across procedure-body edits, and effects
  reuse unchanged procedure summaries while recalculating the changed
  procedure's reverse caller closure. Canceled or incomplete products remain
  unpublished. Added project cache hit/miss/rebuild, dependency-invalidation,
  and reused-entry performance counters; diagnostic and LSP payload contracts
  remain unchanged.

- Clarified `VBA203`, `VBA219`, and `VBA221` cleanup diagnostics. Findings now
  distinguish recognized cleanup candidates from cleanup proven on every exit,
  so existing `Close` and Application-state restore paths are described as
  uncertain rather than reported as absent. Detection criteria, finding
  locations, and suppression behavior are unchanged.

- Fixed Windows Excel VBA imports so LF-only source, including `.cls` class
  modules, is normalized to CRLF before VBIDE import and is no longer
  misidentified as a standard module during `build` or `push`.

- Scaffolded projects now expose `[build].exclude` and exclude generated test
  modules plus `XlflowAssert.bas` from release builds by default; `push` and
  `pack` source selection is unchanged.

- Fixed `run --headless` rejecting a macro because an unrelated procedure in the
  same project contained a GUI boundary. Headless GUI preflight now follows the
  requested macro's conservative call graph while retaining project-wide
  rejection when project dispatch or source ownership is uncertain.

- Fixed workbook-backed test execution for large suites by generating one small
  runner function per executable test case instead of expanding every case into
  a single `RunTest` dispatcher. Hook ordering, parameterized arguments, result
  classification, filtering, isolation, and session behavior remain unchanged.

- Reduced LSP project dependency-update work by reusing canonical procedure
  catalog fingerprints and maintaining file/procedure-level call and reverse
  caller state incrementally. Body-only edits now revisit only changed
  procedures; old and new reverse edges preserve invalidation for removed or
  redirected calls. Module declaration dependencies and uncertain resolutions
  fail open through module/project boundary nodes. Added opt-in dependency node,
  edge, revisit, and fingerprint reuse counters; diagnostic and LSP response
  contracts remain unchanged.

- Reduced duplicate LSP project-resolution preparation by sharing one canonical
  symbol index between procedure-only and full resolver views, reusing
  revision-local overlay fact IDs, and preventing canceled resolution builds
  from entering the cache. Existing call/effect semantics and diagnostic
  payloads remain unchanged.

- Reduced LSP project-resolution allocations by retaining canonical syntax-local
  procedure IR and reading project-dependent call, access, event, and
  resolution-diagnostic facts through immutable resolution views. Existing
  diagnostic results and the materializing compatibility API remain unchanged.

- Improved LSP workspace startup by publishing a bounded, lightweight
  declaration index independently from background semantic indexing. Cross-file
  symbol queries can now use declarations before IR/CFG preparation completes;
  open-document generation, cancellation, and existing LSP response contracts
  remain unchanged.

- Improved LSP diagnostics for VBA modules with at least 10,000 source lines:
  `didOpen` now publishes document-local Fast diagnostics before the delayed
  workspace overlay and Full diagnostics pass, while generation-safe
  cancellation and Full-result replacement remain unchanged.

- Added opt-in LSP startup/project-preparation telemetry for workspace
  discovery, declaration and semantic indexing, snapshots, resolution,
  dependency updates, diagnostics, interactive requests, and scheduler waits.
  Deterministic multi-module and ROneCOne-scale lifecycle benchmarks plus a
  reproducible CPU/allocation/live-heap profiling procedure are documented in
  `docs/specs/lsp-performance-profiling.md`; LSP responses and default logging
  remain unchanged.

- Reduced static-analysis allocation pressure for giant VBA modules by sharing
  immutable module array-variable catalogs, lazily copying branch-local
  Dictionary/Collection, Application-state, and generic data-flow maps, and
  resolving VBA205 project procedure shadowing on demand. Added recovered and
  unknown synthetic benchmark workloads and a ten-sample ROneCOne benchmark
  task; diagnostic identity, ordering, JSON/LSP, batch/realtime, cancellation,
  and process-local cache boundaries remain unchanged.

## v0.31.0

- Updated the tree-sitter-vba parser dependency to v0.12.2. Exported VBA
  procedure attributes with multi-segment names now parse without recovery,
  preserving downstream lint and analysis behavior.

- Reduced revision-scoped semantic query overhead by sharing prepared,
  kernel-specific fingerprints across procedure lanes, using comparable cache
  keys and exact document/procedure invalidation indexes, and separating cold,
  warm, local-edit, and dependency-edit corpus benchmarks. Diagnostic, JSON,
  LSP, cancellation, and process-local cache contracts remain unchanged.

- Added process-local, revision-scoped semantic query reuse for unchanged
  analyzer work. Dependency-aware invalidation, cancellation safety, and
  stderr-only query telemetry preserve existing batch/LSP diagnostics; disk
  and cross-process caching remain out of scope.

- Replaced copied derived CFGs with immutable, revision-scoped `CFGView`
  values. Stable block ordinals, canonical filter identities, shared
  adjacency/query indexes, reachability, and dominators are reused across
  equivalent views with bounded procedure/revision lifetime and safe
  concurrent reads. Existing Graph compatibility and defensive ownership
  boundaries remain available; Array, Object, Error, and return-path
  diagnostics, CLI JSON, and LSP contracts are unchanged.

- Completed the HTTP portion of the indexed semantic-state solver migration.
  HTTP transport facts now use revision-local scalar slots with in-place joins
  and changed-state worklist updates; the fixed-point path no longer clones or
  joins a nested `httpAnalysisState`. Deterministic post-convergence evidence
  replay preserves recognized-client, TLS, credential, timeout,
  module-constant, and download/execute diagnostics, including VBA224
  duplicate suppression, batch/realtime ordering, CLI JSON, and LSP contracts.
  Array source-line/edge-refinement paths remain follow-up migrations.

- Extended the indexed semantic-state solver to advanced Array CFG paths,
  including source-line lifecycle ordering, normal-edge refinement,
  exceptional/uncertain edge handling, and combined runtime/evidence lanes.
  Indexed cursors keep semantic slots separate from diagnostic sidecars while
  preserving `VBA208`, `VBA227`, and `VBA249` findings, evidence, ordering, and
  conservative `ReliableExceptional` behavior. A preflight compatibility
  boundary retains the legacy walker for unsupported participant or transfer
  contracts; compact/legacy counts and fallback reasons remain
  developer-only telemetry. The five-sample ROneCOne measurement and focused
  CPU/heap alloc-space profile are recorded in the corpus specification; the
  retained leaf profile shows a material reduction versus the #713 baseline.

- Restricted array interprocedural fixed-point planning to semantic
  participants discovered from array operations, parameters/returns,
  ByRef/module-state dependencies, and resolved caller/callee closure.
  Deterministic worklist requeues now avoid rescanning unchanged participants,
  while unresolved, dynamic, recovered, and incomplete boundaries fail open
  within the smallest known dependency boundary. Added developer-only
  `array_participant_procedures`, `array_interprocedural_cfg_walks`, and
  `array_worklist_revisits` telemetry; diagnostic, snapshot, CLI JSON, and LSP
  contracts remain unchanged.

- Precomputed immutable module semantic facts once per module/revision,
  including conservative `Option Private Module` state and the compact array
  operation observations used by idempotent setup analysis. Procedure workers
  now share the facts safely, avoiding repeated module-wide source scans and
  normalization while preserving diagnostic, snapshot, CLI JSON, and LSP
  contracts. Extended the opt-in fact-build telemetry with
  `module_option_scans`; cross-revision caching and a complete normalized AST
  remain out of scope.

- Split procedure data-flow execution into lazy generic and HTTP lanes, so
  procedures with no applicable HTTP projections avoid HTTP CFG/state work
  while preserving diagnostic ownership, ordering, suppression, and output
  contracts. Added lane-level planned/skipped, kernel, and CFG telemetry to
  the opt-in performance log; normal CLI JSON and LSP payloads are unchanged.

- Reduced giant-module analyzer allocation pressure by representing procedure
  projections as immutable views over canonical Procedure IR. Facts now retain
  compact indexes and read-only access paths instead of copied declaration,
  statement, expression, call, access, and parameter collections. Hot rule
  consumers now iterate procedure and statement-grouped member facts without
  defensive copies, while explicit owned-copy compatibility boundaries remain.
  Diagnostic and JSON/LSP contracts remain unchanged.

- Added a read-only procedure-resolution overlay for batch `VB052`-`VB054`
  diagnostics, avoiding a second full `DocumentIR` clone while preserving
  materialized `Resolve` compatibility and deterministic resolution results.

- Added immutable tri-state procedure feature summaries and applicability-based
  planning for expensive semantic analyzer domains. Proven-irrelevant domains
  can be skipped before setup, while recovered, unresolved, dynamic, or
  otherwise unknown applicability remains planned conservatively. Opt-in
  `--performance-log` output adds planned/skipped domain counters; findings,
  exit codes, and normal JSON/LSP contracts remain unchanged.

- Consolidated compatible array diagnostics onto one immutable,
  procedure-local array semantic result per analysis revision. `VBA227`,
  deterministic array `VBA249`, `VBA208`, object-array `VBA101`/`VBA102`,
  `VBA241`, and applicable `VBA226` projections reuse shared preparation and
  fixed-point facts while retaining their existing diagnostic ownership and
  conservatism. Performance logs expose `array_kernel_runs`,
  `array_cfg_walks`, and `array_projection_runs`; findings, snapshots, exit
  codes, and normal JSON/LSP contracts remain unchanged.

- Added dependency-driven project semantic capability planning. Enabled
  diagnostics now retain only the transitive capabilities they require, with
  shared resolution/effect/index state constructed at most once per analysis
  revision and irrelevant project setup omitted. Batch and Full LSP analysis
  share the same conservative dependency and participant rules; recovered,
  ambiguous, dynamic, or incomplete evidence fails open, and
  compile-equivalent diagnostics remain unconditional. Capability build counts
  and optional elapsed stages are developer-only stderr telemetry; normal
  findings, snapshots, exit codes, and CLI/LSP payloads are unchanged.

- Added explicit procedure semantic execution plans. The planner now selects
  applicable kernels, projections, and semantic-result dependencies in a
  canonical deterministic order, while immutable kernel results are reused only
  within one procedure/revision. Existing bounded procedure workers and
  cancellation remain in force; rule-level or nested kernel pools and
  persistent cross-run caching are out of scope. `--performance-log` adds
  `analysis_plans`, `planned_kernel_runs`, `skipped_kernel_runs`, and
  `semantic_results_reused` as stderr-only telemetry; findings, snapshots, exit
  codes, and normal JSON/LSP contracts remain unchanged.

- Added opt-in semantic-domain profiling beneath
  `procedure_local_diagnostics` for giant-module `xlflow analyze` workloads.
  `--performance-log` now attributes aggregate source-scan, runtime, array,
  object, dictionary, error, dataflow, resource, Excel, application-state,
  and other procedure-local work, and reports candidate/traversal/kernel work
  counters. Parallel domain timings are cumulative worker time, not an additive
  wall-time partition. Output remains stderr-only and findings, exit codes, and
  JSON output are unchanged when profiling is enabled.

- Added bounded procedure-level parallelism for large single-file
  `xlflow analyze` workloads. Procedure batches share the analyzer's bounded
  execution budget with file workers, merge into source-ordered result slots,
  and preserve deterministic findings, suppression, JSON output, and
  cancellation behavior. Ordinary small files retain the existing fast path.

- Fixed `VB060` false positives for writable member assignments such as
  Excel `Range.Hidden`, including member access with an omitted `With`
  receiver. Incomplete member names are no longer treated as proven constants.

- Reused immutable file and procedure analysis facts across analyzer rule
  families. Shared declaration/constant/procedure indexes, statement and
  expression lookups, member-expression projections, and constant overlays
  avoid repeated preparation for large single-module analyses; diagnostic IDs,
  ranges, severities, and public output remain unchanged.

- Improved project-local call graph construction by indexing canonical
  procedure candidate identities, avoiding a full procedure-node scan for each
  uniquely matched call while preserving conservative resolution behavior.
- Bounded `effects.Build` fixed-point propagation for large call graphs by
  separating compact semantic state from deterministic diagnostic witnesses,
  retaining the existing effect/error/uncertainty provenance contract while
  avoiding redundant transitive growth. Added effect-summary worklist and
  propagated-fact performance counters, indexed reachable CFG queries, and
  dedicated large-callgraph benchmark guidance for before/after measurements.
  On the recorded Windows host, provenance-heavy effect workloads reduced
  median wall time by 74.7–88.5% and `B/op` by 64.2–67.5%; ROneCOne's
  `effect_summaries` stage was approximately 0.3% of total analysis time and
  was not a confirmed end-to-end hotspot.

- Added canonical large-single-module analyzer performance telemetry for
  `xlflow analyze --performance-log`, including aggregate workload counters and
  maximum file/procedure dimensions. Profiling remains opt-in and stderr-only;
  analyzer findings, exit codes, and `--json` output remain compatible. Added
  developer-only synthetic and ROneCOne benchmark guidance.

- Fixed false positives in the shared `VBA227`/`VBA249` array-use scan when a
  qualified member call such as `Application.OnTime(...)` or
  `driver_.TableToArray(...)` shares its name with a local scalar or
  array-returning procedure. Member names are no longer mistaken for local
  array indexing.

- Improved large-project `VBA227` analysis throughput by materializing each
  file's Procedure IR and module declaration projections once and reusing the
  immutable inputs across array fixed-point solvers.

- Reduced `VBA227` false positives after line-continuation `Split` assignments
  inside conditional and `With` blocks. Recognized array-factory assignments
  now establish allocation before subsequent bounds and indexed accesses.

- Reduced `VBA227` false positives for valid colon-separated dynamic-array
  declarations such as `Dim values(): ReDim values(...)`. The dedicated
  lifecycle pass now carries that allocation into subsequent array operations
  while preserving fixed-array `ReDim` diagnostics.

- Reduced `VBA227` false positives when an allocated project-local array return
  is passed directly to a private `ByRef` array helper, including nested calls
  on one source line. Unknown and conditionally allocated returns remain
  conservative.

- Reduced `VBA227` false positives in sorted collection helpers. Sorted map
  and sorted set kind branches now carry generic collection array allocation
  into their private `ByRef` helpers.

- Reduced `VBA227` false positives in class collection helpers. Rejecting
  guards that validate a configured collection role or kind now carry the
  corresponding generic collection array allocation into private `ByRef`
  helpers, while unguarded collection access remains reported.

- Reduced `VBA227` false positives in configured class storage members. Internal
  collection, data-row, and aggregate-error accessors/mutators now retain the
  owning instance's proven array allocation when they call private `ByRef`
  helpers.

- Reduced `VBA227` false positives for private, idempotent module-array setup
  helpers. A module-scoped Boolean ready guard followed by plain `ReDim` and a
  final `True` assignment now carries its allocation into downstream private
  helpers, while externally writable guards and resettable arrays remain
  conservative.

- Reduced `VBA227` false positives when a private `ByRef` array-output helper
  allocates a caller-local array that is then passed to another private helper.
  Proven output allocation now follows local array arguments without widening
  module-array propagation.

- Reduced `VBA227` false positives when a module-level array is allocated by a
  public entry or class initializer and then read through a same-module
  private helper chain. The entry-state proof requires every resolved caller
  to establish the allocation and remains conservative for cross-module or
  unresolved calls.

- Reduced `VBA227` false positives in Variant-to-Byte-array `ByRef` adapters.
  `(vbArray Or vbByte)` guards, binary-stream `Read(-1)` results, and the
  `vbNullString` empty-array idiom now flow through normal CFG exits while
  project-local non-returning error helpers are excluded from normal state;
  element access on a known empty Byte array remains diagnosed.

- Reduced `VBA227` false positives when a private helper returns a dynamic
  array and its successful length through paired `ByRef` outputs. Positive
  length guards now carry the array allocation proof into downstream helpers,
  while calls whose guarded array use is unreachable under literal `False` or
  zero arguments no longer poison that proof.

- Reduced `VBA227` false positives for invocation adapters that allocate a
  `ByRef` output array only when a collection has a positive count. The proof
  now preserves that conditional state through positive-count branches and
  numeric `Select Case` dispatches, including nested project-local helpers.

- Fixed Procedure IR argument slots for explicit VBA line continuations so
  interprocedural `VBA202` object-state and `VBA227` array-allocation proofs
  follow the actual arguments.

- Reduced `VBA227` false positives when a project-local array-length helper
  returns `UBound(values) - LBound(values) + 1` on success and zero from its
  error-recovery path, including a typed VBA function that falls through from
  its recovery label to the implicit zero return. The same proof now recognizes
  `UBound(values) + 1` helpers and Variant parameters, so positive-length
  branches establish array allocation, including when the positive result is
  first stored in a scalar local and compared later. The helper's handled probe
  and invalid allocations remain diagnosed conservatively.

- Reduced `VBA227` false positives for whole-array `arr() = ...` assignments,
  `ParamArray` allocation, qualified/nested array factory calls, and proven
  allocated arrays passed through unique project-local `ByRef` helpers.

- Reduced `VBA227` false positives for unique project-local array-return helper
  chains. Chains are now resolved independent of declaration order; public and
  ambiguous calls remain conservative. The same restricted proof carries
  allocated arrays through nested project-local `ByRef` helper chains.

- Reduced `VBA227` false positives by excluding definitely failing constant
  `ReDim` branches from normal array return summaries when no local error
  handler can recover them. The corrected whole-array state also removes the
  corresponding deterministic `VBA249` duplicate runtime findings.

- Fixed lifecycle ordering within a multiline CFG block: `VBA227` now evaluates
  operations in source order, while `VBA208` and `VBA249` retain their existing
  CFG-block semantics.

- Reduced `VBA227` false positives for deterministic plain `ReDim` and
  recognized array-factory assignments on `On Error Resume Next` exceptional
  edges. Whole-array arguments such as `ConvertToJson(values(), 4)` are no
  longer treated as indexed accesses at the call site; `IsArray(variant)` true
  branches now establish allocation for guarded whole-array assignments; and
  `ReDim Preserve` remains conservative when its prior allocation or shape is
  unknown.

- Reduced `VBA227` false positives when module-level arrays initialized by a
  dominating private setup call, including form/class initialization, are
  passed through private `ByRef` helpers. Conditional setup calls remain
  conservative.

- Reduced `VBA227` false positives for growable Byte buffers that use a guarded
  `UBound` capacity probe under `On Error Resume Next` followed by conditional
  `ReDim Preserve` and a bounded write loop. Unrelated `Resume Next` probes
  remain conservative.

- Reduced `VBA227` false positives for class-level dynamic arrays configured by
  project-local `Friend`/`Private` helpers: proven `ByRef` `ReDim` effects now
  flow through matching rejecting role guards and validated role branches.

- Reduced `VBA227` false positives for guarded non-empty `String` assignments
  to dynamic `Byte` arrays, while keeping unguarded empty-string paths
  conservative.

- Reduced `VBA227` false positives for private recursive `ByRef` array helpers
  when an allocated external entry is proven.
- Reduced repeated canonical CFG `IsReachable` query cost by reading cached
  reachability membership directly instead of cloning the full reachable set;
  default and `NormalOnly` semantics are unchanged.

## v0.30.2

- Fixed LSP `VB029` false positives for declared UDT member receivers and VBA
  built-in functions used in member chains such as `GetObject(...).ExecQuery(...)`.

- Added bounded parallel execution for independent per-file batch analysis
  stages. Findings remain deterministic, cancellation is preserved, and large
  synthetic projects show substantial wall-clock reductions.

- Improved repeated CFG query performance by reusing immutable statement,
  adjacency, and reachability indexes for analyzer graph queries. CFG semantics
  and diagnostic output are unchanged.

- Improved batch ByRef analysis by computing each file revision once and
  reusing the typed diagnostics for both runtime-safety and compile-equivalent
  projections. Diagnostic output and the `VBA206`/`VBA228` contracts are
  unchanged.

- Improved `VBA202` batch analysis scalability by gating object analysis behind
  the rule, reusing per-procedure CFG/object-flow artifacts, and propagating
  interprocedural summaries and entry states through dependency worklists.
  Diagnostic output and conservative propagation semantics are unchanged.

- Fixed `VB050` false positives for `Friend` procedures in worksheet and
  `ThisWorkbook` document modules. `Friend` remains rejected in standard
  modules, matching Excel/VBE behavior and issue #656.
- Added opt-in `xlflow analyze --performance-log` batch-analyzer profiling.
  Stage timings, result counts, outcomes, and stable workload counters are
  written to stderr without changing analyzer findings, exit codes, or the
  `--json` stdout envelope. Added deterministic 100/500/1000-procedure scaling
  and real-world corpus benchmark guidance for comparing stage costs and
  allocations.
- Improved batch ByRef call resolution by reusing parsed project symbols and
  indexing exact and qualified-name lookups, avoiding a full project-symbol
  scan for every call site while preserving ambiguity and visibility behavior.
- Reused batch-built procedure IR and CFG artifacts in Intel diagnostics to
  avoid rebuilding the same immutable file revision during `xlflow analyze`.

## v0.30.1

- Fixed `VB053` false positives for valid unqualified Excel/TypeLib enum
  constants such as `xlCenter`, `xlThin`, and `xlContinuous` when metadata
  contains the same name under multiple enum definitions.

- Fixed `VBA225` false positives when a local, parameter, or module-level VBA
  binding such as `cells` shadows Excel's unqualified `Cells` function. The
  Procedure IR now gates the textual fallback, including propagated helper
  summaries, while explicitly typed `Range` and `Worksheet` bindings remain
  eligible.

## v0.30.0

- Completed the `VB012` procedure-terminator compatibility audit across the
  `Sub`, `Function`, `Property Get`, `Property Let`, and `Property Set` opener
  matrix in standard, class, `ThisWorkbook`, and worksheet document modules.
  Excel 16.0 build 17932 accepts `Property Get` with `End Sub` or
  `End Function`; those accepted forms now use non-blocking, suppressible `VB066`
  style warnings, while VBE-rejected mismatches remain `VB012` compile errors
  that block source preflight. Parser structure, VBE validity, and style policy
  are documented and covered separately.
- Fixed `VBA214` false positives when a narrow `On Error Resume Next`
  compatibility probe captures `Err.Description` before clearing the error and
  restoring normal error handling.
- Added a shared, Excel-free VBA constant-expression evaluator for issue #595.
  Typed `Known` / `Unknown` / `Invalid` results now power Optional defaults,
  Const and Enum references, fixed-array bounds, and `ReDim` bounds across
  batch and LSP analysis. Runtime calls, ambiguous or unresolved values, and
  safely unmodelled overflow remain fail-open instead of becoming diagnostics.

- Added default-enabled `VBA249` deterministic runtime-error diagnostics for
  proven division, numeric-operand, conversion, and array allocation/bound
  failures derived from shared constant, type, CFG, and dataflow facts.
  `runtime-error` findings use `error` severity but remain inline-suppressible
  and non-preflight-blocking so they stay distinct from VBE compile-equivalent
  errors; unknown `Variant`, late-bound, external, locale-dependent, and
  branch-merged values remain silent.

- Fixed `VBA204` false positives for project-specific labels used as shared
  cleanup or loop-finalization paths, while retaining findings for normal
  fallthrough into logging, error reporting, or arbitrary handler code. Cleanup
  recognition now uses parsed assignments and exact IR call members, so string
  contents and longer cleanup-like identifiers cannot suppress a finding.

- Added default-enabled, compile-equivalent `VB062`–`VB065` syntax
  diagnostics for provably invalid conditional branches, `Select Case`
  branch ordering, malformed `Open ... For <mode>` shapes, and malformed
  `TypeOf` expressions. Lint, LSP, and source preflight share unsuppressible,
  preflight-blocking errors; ambiguous parser recovery remains `VB014`.

- Reduced `VBA202` false positives for private object helpers, successful Excel
  member/factory assignments, read-only `ByRef` aliases, UserForm controls,
  and error-handler cleanup paths. Public or unresolved boundaries,
  `On Error Resume Next`, and nullable object results remain conservative.
- Fixed `VBA222` false positives for unresolved external public API types when
  the project or generated TypeLib resolution view is incomplete. Project-local
  inaccessible and ambiguous type findings remain unchanged.

- Fixed the bundled `XlflowDebug` scaffold helper so `new` projects and helper
  modules installed by `init --with-module` produce no default `xlflow analyze`
  findings. ParamArray array-bound checks use narrow `VBA227` suppressions, and
  optional debug-pipe write/close failures now return checked best-effort results.

- Expanded static array-operation validation for issue #593. Shared array
  shapes now cover fixed and dynamic arrays, multidimensional declarations,
  `Variant` values, array-returning procedures, `Array(...)`, `ParamArray`, and
  `ByRef` flows. The analyzer can validate statically provable `ReDim`,
  `Erase`, `LBound` / `UBound`, and `For Each` source misuse while preserving
  `VBA208` ownership for `ReDim Preserve` and conservative handling for
  unknown `Variant` state. Compile-equivalent declaration and constant
  assignment cases remain separate from runtime-safety warnings.

- Added default-enabled, compile-equivalent `VB059` call-syntax diagnostics.
  Lint, LSP, and source preflight now reject explicit `Call` statements without
  argument parentheses, standalone empty or multi-argument parenthesized calls,
  Function calls used in expressions without required parentheses, and
  syntactically identifiable invalid `Call` targets. Legal parenthesized
  ByRef/ByVal idioms remain separate as the existing `VB022` maintainability
  warning.

- Added opt-in `VBA248` maintainability analysis for opaque positional Boolean
  control arguments. Multiple positional `True`/`False` literals are reported
  with structured call-site context, while named arguments suppress the
  single-literal heuristic and conventional single flags remain clean.
  `xlflow metrics` now exposes additive Boolean-parameter and direct-control
  branching measurements without adding a declaration-level diagnostic.

- Added default-enabled, compile-equivalent `VB055`–`VB058` diagnostics for
  duplicate and undefined procedure labels, mismatched `Next` control
  variables, and invalid loop/procedure `Exit` statements. Lint, analyze,
  preflight, and LSP surfaces share conservative procedure IR/CFG facts;
  recovery and conditional-compilation uncertainty fails open, and the
  errors remain preflight-blocking and unavailable to inline suppression.

- Fixed `VBA201` to require a receiver resolved as `Excel.Range` before
  tracking nullable `Range.Find` results, avoiding false positives for
  project-defined `.Find` methods.

- Fixed `VBA209` to ignore `Set object = Nothing` assignments, including inline
  conditional assignments, while retaining diagnostics for scalar `= Nothing`
  object comparisons.

- Added deterministic procedure and module hotspot ranking to `xlflow metrics`
  (`metrics.hotspots`, schema version 1, score model
  `percentile_equal_weight_v1`). The report exposes raw and normalized
  architectural signals, supports independent top-N and percentage selectors
  through `[metrics.hotspots]`, and emits metrics-owned `MX002` entries (top-N
  informational, threshold-selected warning) while retaining the complete
  metrics payload. Hotspot scores are maintainability review signals rather
  than definite analyzer findings.

- Added default-enabled `VBA246` HTTP transport-security analysis and `VBA247`
  timeout reliability analysis for common XMLHTTP, ServerXMLHTTP, WinHTTP, and
  identifiable ADODB.Stream download-and-launch patterns. Findings are
  procedure-local, realtime, warning-level, non-blocking, inline-suppressible,
  and expose redacted `http_security` / `http_reliability` context. Added exact
  `[analyze].development_http_origins` exceptions for plain-HTTP credential
  development flows while retaining `VBA224` as the generic fallback.

- Added project-level `[preflight].allowed_diagnostics` waivers for every
  registry-owned source-preflight blocker. On each supported lint, analyze, or
  LSP surface, waived diagnostics retain their error severity and suppression
  behavior, while workbook commands proceed with deterministic
  occurrence-count warnings; parser, infrastructure, duplicate-component, and
  UserForm integrity failures remain non-waivable.

- Added default-enabled, compile-equivalent `VB052`–`VB054` diagnostics for
  provably invalid project-local call targets, ambiguous bare Enum members,
  and undeclared `RaiseEvent` targets. Batch lint/analyze and LSP Full share
  the canonical procedure resolver and fail open for external, built-in,
  late-bound, dynamic, conditional, partial, or otherwise incomplete models;
  all three errors are unsuppressible and block source preflight.

- Added default-enabled `VBA245` file/path safety analysis for destructive VBA
  statements, FileSystemObject write/delete operations, workbook SaveAs paths,
  wildcard and traversal hazards, unchecked overwrites, external-input-derived
  paths, and missing local temporary-file cleanup. Findings include an additive
  `file_operation` context and retain `VBA224` as the compatibility fallback
  when the specialized rule is disabled.

- Added source-only `xlflow metrics` procedure complexity reporting with a
  versioned JSON schema (`metrics.schema_version = 1`) and deterministic values
  for cyclomatic complexity, nesting, statements, source lines, branches,
  loops, `GoTo`, exits, parameters, `ByRef` parameters, locals, and call
  fan-out. Optional `[metrics.thresholds]` settings emit metrics-specific
  `MX001` warnings and exit `1` while retaining the complete metrics payload;
  exclusions are configured independently through `[metrics].exclude`.

- Added default-enabled, compile-equivalent `VB050` module declaration-context
  diagnostics and `VB051` invalid-`Me` diagnostics. Checks use canonical
  standard/class/document/UserForm metadata across lint, LSP, and source
  preflight, keep unknown type-dependent `WithEvents` cases fail-open, and
  remain separate from style rule `VB006`. Extended the developer-only VBE
  oracle schema v1 with class, UserForm, and document module probes while
  retaining `.bas` fixture compatibility and cleanup-gated promotion.

- Added default-enabled, batch-only `VBA244` analysis for recursive and cyclic
  project-local procedure dependencies. Normal analysis now reports one
  deterministic representative `call_cycle` witness per cyclic SCC, retaining
  severity, event-handler, dangerous-effect, cross-module, and uncertainty
  context aggregated across the component. Explicit graph inspection may still
  expose exhaustive elementary cycles; this intentional finding-multiplicity
  change prevents dense call graphs from causing elementary-cycle explosion.
- Fixed `VB023` false positives for valid composite `For Each` control targets
  such as array elements. The rule now resolves bare control identifiers from
  Procedure IR declarations and remains conservative for unresolved composite
  targets.
- Fixed `VB004` false positives for narrow `On Error Resume Next` probes that
  restore handling on the same physical line, after a colon-separated
  statement, or by switching to an explicit error handler. Procedure exits
  without restoration remain covered by the rule.
- Fixed `VB010` false positives for mutually exclusive conditional-compilation
  procedure declarations that share a common terminator after `#End If`.
- Fixed the developer-only VBE oracle cleanup gate so unrelated Excel
  instances started concurrently remain untouched and observable without
  invalidating cleanup of the oracle-owned process.
- Fixed `VB009` false positives for valid, closed VBA string literals where a
  literal backslash is adjacent to doubled quote characters.

- Added opt-in `VBA242` performance analysis for expensive operations over
  entire rows, columns, worksheets, or unbounded `UsedRange` expressions.
  Findings use `information` outside loops and `warning` in reachable loops,
  accept explicit bounded ranges, and recommend deriving bounded last-row or
  last-column limits. Configure it with
  `detect_expensive_full_range_operations` or disable it with
  `[analyze].disabled_rules = ["VBA242"]`.

- Added opt-in `VBA243` performance analysis for bulk or repeated
  `Range.Value` transfers where `Range.Value2` may avoid unnecessary
  Date/Currency coercion. Findings use `information` outside loops and
  `warning` for reachable repeated transfers, remain conservative around
  intentional Date/Currency handling, and can be configured with
  `detect_value2_performance_opportunities` or disabled with
  `[analyze].disabled_rules = ["VBA243"]`.

- Added default-enabled `VBA241` performance analysis for reachable
  `ReDim Preserve` statements inside VBA loops. The rule covers all supported
  loop forms, distinguishes loop-variable-dependent growth from repeated
  constant-size reallocation, raises nested-loop findings to `warning`, and
  recommends preallocation or geometric capacity growth. Configure it with
  `detect_redim_preserve_in_loops` or disable it with
  `[analyze].disabled_rules = ["VBA241"]`.

- Added default-enabled, compile-equivalent `VB046` duplicate-declaration and
  `VB047` invalid-declaration-placement lint diagnostics. Both are high-precision
  errors emitted by batch lint and the LSP, block source preflight, and cannot be
  disabled or suppressed inline.

- Added default-enabled, compile-equivalent `VB048` procedure-parameter and
  `VB049` Property-accessor contract lint diagnostics. The checks validate VBA
  parameter declaration constraints and same-name Get/Let/Set signatures in
  batch lint and the LSP, fail open only where type resolution is unknown or
  ambiguous, and block source preflight without allowing inline suppression.
  Optional-default validation recognizes VBA decimal, hexadecimal, octal, and
  numeric type-suffix literals while leaving String-suffix references unknown.

- Fixed `VB022` false positives on parenthesized `ElseIf` and conditional-
  compilation `#If` expressions by recognizing only whitespace-separated
  parenthesized procedure calls.

- Added opt-in `VBA240` project-wide analysis for module-level mutable state.
  The analyzer builds per-procedure read/write sets, aggregates field readers
  and writers across uniquely resolved call paths, reports structural lifecycle
  coupling, and exposes informational `analysis_metrics.module_state` output.
  Constants and read-only configuration are classified separately, and fan-in
  counts alone do not produce findings. Collection classification is independent
  of procedure order, built-in type matching avoids user-defined name substrings,
  and procedure metrics are emitted deterministically.
- Fixed `VBA240` false positives where multiple confirmed roots only read a
  field while its writer was unreachable from every confirmed root. Findings
  now require an observed reachable write or mutation before reporting
  cross-root lifecycle coupling.
- Updated `tree-sitter-vba` to v0.12.0. VBA declaration type characters
  (`$`, `%`, `&`, `!`, `#`, `@`, `^`) now count as explicit types for `VB005`
  and `VB019`; invalid `Dim`/`ReDim` keywords after a declaration comma are
  reported as `VB014` without synthesizing declarator diagnostics. Formatter
  recovery leaves these invalid declarations unchanged.

- Fixed `VB020` false positives for procedure-local variables and constants
  declared with VBA type-declaration characters. The declaration and reference
  sides now use the same identifier identity while write-only locals remain
  reportable.

- Added default-enabled `VBA239` SQL-construction safety analysis for ADO and
  DAO execution boundaries. Findings track SQL value/identifier/LIKE roles,
  locale-sensitive formatting, manual quoting, and parameterized
  `ADODB.Command` usage without claiming complete SQL-injection proof.
- Strengthened `VBA202` object use-before-`Set` analysis with CFG-based,
  branch- and interprocedural tracking across locals, parameters, module and
  `Static` state, explicit `Nothing` resets, `ByRef` mutations,
  `As New`/constructor initialization, exceptional paths, and nullable
  function/callee returns. Unresolved calls no longer imply initialization.

- Fixed `VB014` false positives for valid date-literal and named-argument colons,
  UDT fields named `Next`, and repeated conditional-compilation guards.
- Fixed `VB029` false positives for project-visible public assignments, intrinsic
  `Err` assignments, bang-member targets, and function names with VBA type
  declaration suffixes.
- Fixed `VB045` false positives caused by UDT fields, local shadowing,
  conditional project overloads, and incomplete `Application.Run` signatures.
  Argument binding now fails closed unless the call target and signature are
  unambiguous; batch analysis also records the rule's projected `analyze`
  surface for corpus and preflight consistency.

- Added default-enabled `VBA236` command-execution safety analysis for VBA
  `Shell`, `WScript.Shell.Run`/`Exec`, `ShellExecute`, `cmd.exe`, PowerShell,
  and script-host launches. Findings distinguish potential injection from
  general process-launch risk and expose launcher, interpreter, command-role,
  origin, credential, observability, and unquoted-path context with Windows
  quoting guidance. Process-launch ownership moves from generic `VBA224` to
  the new configurable `detect_unsafe_command_construction` rule.
- Added default-enabled `VBA237` warnings for handlers, cleanup paths,
  `On Error Resume Next` regions, and ignored Boolean success results that lose
  failure information across uniquely resolved local call chains. Batch and
  LSP Full diagnostics share provenance-preserving procedure summaries and
  report the location where the failure signal is lost.
- Added default-enabled `VBA238` performance warnings for loop-invariant Excel
  object-model member chains. Batch and real-time analysis normalize equivalent
  constant lookups, ignore iterator-dependent expressions, and suggest hoisting
  the invariant chain into a cached local. Configure it with
  `detect_loop_invariant_excel_object_resolution` or disable it with
  `[analyze].disabled_rules = ["VBA238"]`.
- Fix false-positive `VBA205` findings for local, parameter, and project symbols that shadow Excel root names, including procedure declaration and `Attribute` lines.

- Expanded `VBA212` to analyze AST operand relationships across eager `And`,
  `Or`, `IIf`, `Choose`, and `Switch` expressions, including nested
  member/index access, `IsArray` bounds operations, and uniquely resolved
  side-effecting property getters. Diagnostics now identify the guarded object
  and unsafe operand range precisely.

- Added high-confidence `Scripting.Dictionary` and `Collection` safety
  diagnostics for `CompareMode` ordering, repeated key/item materialization,
  key normalization, late-bound comparison constants, mutation during
  iteration, and one-based indexing. Guard analysis now distinguishes definite
  missing keys from uncertain existence and recognizes safe local probes,
  aliases, construction, and uniquely resolved helper effects.
- Fixed `VBA204` false positives for qualified `_Cleanup` labels and handler
  labels whose only implicit predecessor is a non-returning `Err.Raise` call.
- Fixed `VBA203` false positives when a saved `Application` property value is
  restored after a clean/dirty CFG merge, after `Err.Raise`, or under a repeated
  unchanged guard.
- Added developer-only corpus review commands for exact diagnostic ranges,
  schema-valid ledger drafts, and read-only project/rule-focused verification;
  added an extensible machine-checked rule-contract marker inventory to prevent
  protected specification metadata from drifting from the registry.
- Fixed `VBA219` false positives for `Workbooks.Open` assignments to
  non-Workbook locals or return slots and for direct ownership transfer through
  a Workbook-valued Function return.
- Fixed `VBA202` false positives for `For Each` object iterators and type
  qualifiers that share a name with a local object variable. Module fields and
  persistent `Static` objects are now tracked conservatively and are accepted
  only after a dominating or proven callee initialization.
- Fixed `VBA224` false positives where built-in, module, and local constant
  identifiers were treated as separate unknown inputs flowing to sensitive
  APIs.
- Fixed `VBA226` false positives where ordinary arrays were treated as
  `Range.Value` results, nested `Cells` calls were mistaken for the outer
  `Range` receiver, or a dynamic range was provably multi-cell from one known
  extent.
- Fixed `VBA223` false positives for credential-adjacent URL/resource names,
  qualified assignment receivers, Digest header fragments, nested `With`
  statement rescans, and obvious self-describing test credentials.
- Fixed `VBA208` false positives for one-dimensional `ReDim Preserve`, stable
  symbolic non-final dimensions across CFG joins, and indexed member-array
  targets that were incorrectly attributed to their receiver arrays.
- Fixed `VBA222` false positives for standard OLE Automation interfaces and
  the VBA `VbAppWinStyle` enum, and stopped qualified external types from
  resolving through an unrelated library's same-named type.
- Fixed `VBA228` false positives for literal ByRef temporaries, array-valued
  Function return slots, local value symbols that shadow same-named project
  procedures, and module-qualified project types. Literal temporaries remain advisory
  `VBA206` warnings instead of blocking source preflight.
- Fixed `VBA229` false positives for project UserForm/document types and
  embedded VBA/Excel enum types, and prevented a missing or incomplete generated
  TypeLib manifest from turning an unsupported type-name absence claim into a
  blocking diagnostic.
- Fixed VBA209 false positives for whole-array assignments and arrays nested in
  function, `LBound`, or `UBound` arguments, including incorrect CFG block-start
  source attribution.
- Reduced duplicate VBA220 event-reentry warnings when one resolved call
  carries multiple effect and uncertainty facts; one representative warning is
  retained per statement/call boundary.
- Reduced conservative data-flow analysis allocation pressure by comparing
  deterministic propagation paths without repeatedly serializing them, and
  indexed effect-summary candidate lookup so matching one call no longer
  clones the complete project summary. Added developer-only real-world corpus
  benchmarks and profiling commands for the `std-vba` and `ronecone` analyzer
  hotspots.
- Added context-aware cancellation to procedure-level `VBA224` dataflow
  analysis and propagated explicit cancellation errors through batch and
  real-time analyzer paths.
- Fixed VBA LSP hover for procedures in open documents so `'''` and Rubberduck
  documentation comments are displayed through the lightweight symbol path.
- Defined reviewed static-analysis corpus evidence with exact expected and
  forbidden diagnostic contracts, durable false-positive records, and
  reviewed-only per-rule precision metrics. Added developer tasks for printing
  the metrics and selecting bounded, deterministic unreviewed candidates by
  rule from committed evidence.
- Made `VBA224` finding emission independent of dataflow worklist scheduling by
  projecting diagnostics only after block-entry states reach a fixed point.
- Re-enabled all 16 pinned static-analysis corpus projects. Analyzer type
  inference now terminates on self-referential `Set` assignments without losing
  earlier assignment context, project-effect propagation uses indexed
  membership, and procedure dataflow converges through a deterministic
  reverse-postorder worklist on large nested control-flow graphs.
- Added `VBA229`, an unsuppressible compile-equivalent diagnostic for
  unresolved procedure-local `As <Type>` names. It shares production
  built-in, host/TypeLib, and project-symbol resolution across analyze and LSP.
- Defined VBE-verified compile-equivalent severity and preflight policy. Split
  deterministic argument binding into `VB045`, scalar `Set` errors into `VB037`,
  and definite ByRef type mismatches into `VBA228`; `VB030`, `VBA206`, `VB001`,
  `VBA214`, and `VBA225` remain warning-level inference/runtime-safety/policy
  diagnostics, and compile-equivalent findings cannot be hidden by inline
  suppression.
- Clarified VBE oracle fixture binding/evidence roles and coverage reporting.
  Compile-equivalent bindings now remain distinct from language, policy, and
  maintainability observations; `sub-parenthesized-call` is unbound with a
  maintainability role, `missing-set-object-assignment` records a policy role,
  and `unknown-named-argument` is now fully bound to `VB045`.
- Stabilized the local VBE oracle cleanup path by closing the disposable
  workbook before quitting Excel, allowing delayed owned-process exit within a
  bounded drain, preserving fail-closed behavior for unexpected Excel
  processes, and emitting structured cleanup diagnostics. Oracle batches now
  use a crash-released Windows cross-process lock and reject concurrent local
  runs with `oracle_already_running`.
- Added Excel-free VBE oracle binding coverage validation. Rejected fixtures
  can now declare accepted `negative_controls`; bound rules require rejected
  positive evidence and accepted forbidden coverage across all declared
  analyzer surfaces, while historical unbound fixtures remain visible in a
  deterministic coverage report.
- Extended the VBE oracle binding contract to resolve diagnostic codes against
  the shared static-analysis registry and validate supported surfaces and
  severities. The public `xlflow rules --json` metadata now includes additive
  `surfaces` and `supported_severities` fields.
- Added the local-only Windows Excel/VBE oracle harness for focused static-
  analysis compile evidence, with sequential disposable workbooks, known
  accept/reject controls, observational and strict JSON modes, explicit
  promotion, provenance metadata, and deterministic Excel-free fixture
  contracts. Fixtures now also carry explicit diagnostic binding metadata so
  unbound, partially-bound, bound, and not-applicable evidence can be validated
  independently of later binding-coverage work. The oracle is
  not invoked by production commands or GitHub Actions; contributors should run
  relevant cases locally when changing VBA semantics.
- Added default-enabled `VBA223` security warnings for likely hardcoded VBA
  credentials, with structural matching, placeholder filtering, fixed
  `[REDACTED]` diagnostics, and independent configuration/inline suppression.
- Added default-enabled batch `VBA222` warnings for public APIs that expose
  private, unexposed, ambiguous, or unresolved types. The rule covers
  procedures, properties, custom events, and `VB_Exposed` classes/interfaces,
  while excluding host-required event handlers and remaining non-blocking.
- Added default-enabled `VBA224` conservative procedure-local source-to-sink
  analysis with shared batch/LSP diagnostics, explicit source/sink/path JSON
  context, narrow sanitizer contracts, and non-blocking inline suppression.
- Added default-enabled `VBA226` warnings for unsafe `Range.Value` / `Value2`
  scalar, one-dimensional, dimension/order, bounds, and destination-shape
  assumptions, with conservative procedure-local shape tracking in batch and
  real-time analysis.
- Added default-enabled `VBA227` array lifecycle and dimension-safety warnings
  with CFG allocation/erase tracking, conservative Variant handling, object-array
  missing-`Set` checks, and project-local array return summaries. Existing
  `VBA208`, `VBA209`, and `VBA226` ownership and finding contracts remain stable.
- Improved opt-in `VB021` to analyze project call-graph roots, host events, tests,
  `WithEvents` handlers, UserForm metadata, and dynamic callbacks before
  reporting unreachable private procedures.
- Improved opt-in `VB021` to treat externally callable public standard-module
  APIs as possible roots, preventing false warnings for private helpers in
  scaffolded and user-authored helper libraries.
- Documented the `VBA225` analyzer contract for issue #452: repeated
  cell-by-cell Excel object-model work inside loops, nested-loop context,
  helper-call coverage, small fixed-loop exemptions, and bulk array/range
  remediation guidance.
- Strengthened opt-in `VBA210` return-path analysis to cover `Function` and
  `Property Get` CFG exits, early exits, error-handler paths, shared cleanup,
  dominating assignments, object/value return assignment syntax, and
  non-returning `Err.Raise` error paths.

## v0.29.0

- Fixed `VB004` false positives for bounded `On Error Resume Next` probes that
  check `Err.Number` and restore normal handling, `VB022` false positives for
  intrinsic function argument expressions, and `VB029` false positives for
  multiline comparison arguments such as `vbTextCompare) = 0`.
- Added procedure-scoped incremental LSP diagnostics with 300 ms Fast and
  two-second idle Full publication, request-scoped workspace resolution,
  reusable IR/CFG procedure fragments, indexed source positions, and stage
  performance counters. Large-module Full analysis no longer repeats
  workspace symbol copies or line-prefix scans, while generation, suppression,
  diagnostic range, and close/reopen safety are preserved. Obsolete IR/CFG
  fragment revisions are pruned after successful rebuilds so repeated edits do
  not accumulate unreachable large-module artifacts.
- Fixed Fast LSP procedure diagnostics to retain enclosing conditional-
  compilation branches when a procedure follows an earlier module procedure.
- Fixed new-project helper scaffolds to avoid unused `VB004` inline-suppression
  warnings during `xlflow lint`.
- Fixed `VB014` false positives when valid VBA identifiers such as `nextChar`,
  `nextSlot`, or `NextHashCapacity` begin with the `Next` keyword text.
- Improved LSP responsiveness for very large VBA modules by removing a
  superlinear real-time diagnostic traversal, making document open analysis
  asynchronous, preventing stale workspace overlays from publishing after
  changes or reopen, and propagating cancellation through expensive analysis.
- Updated `tree-sitter-vba` to v0.11.1 so VBE-exported procedure `Attribute`
  statements, including `Load` and `Name` targets, parse without recovery nodes.
- Made `VBA206` a default-enabled, real-time non-blocking warning for runtime-
  safety ByRef forms. Definite VBE-rejected type mismatches are reported by the
  unsuppressible, preflight-blocking `VBA228` compile-equivalent diagnostic;
  `VBA206` continues to cover temporary values, indirect member/array
  expressions, and common `PtrSafe` pointer-width declaration mistakes.
- Updated `golang.org/x/text` to v0.39.0 to include the latest invalid-input
  handling security fix.

## v0.28.0

- Added default-enabled batch `VBA221` warnings for direct calls to local
  helpers that can leave an `Application` property changed. The warning keeps
  `VBA203` at the root assignment, reports only the immediate caller, preserves
  callee uncertainty, and remains non-blocking and locally suppressible.
- Fixed `VBA220` to ignore non-Excel `Select`/`Activate` calls, avoid duplicate cell-write and workbook-structure risks, and recognize safely restored event guards around delegated cell work.
- Fixed `xlflow analyze` performance for `VBA215`, `VBA218`, and `VBA220`: typed Excel-call rules now reuse each batch file's parsed analysis snapshot, and `VBA220` preparation is skipped when the rule is disabled.
- Added default-enabled batch `VBA220` warnings for supported Excel and UserForm event handlers that can re-enter themselves or trigger related event chains. The rule uses uniquely resolved local call effects, reports unresolved calls as uncertainty, recognizes CFG-proven `Application.EnableEvents` cleanup for Excel events, and remains non-blocking and locally suppressible.
- Added default-enabled real-time `VBA219` warnings for locally acquired
  Workbooks and VBA file handles that can reach a normal, error, termination,
  or unknown exit without a recognized Close path. The rule recognizes local
  aliases, cleanup handlers, and object-returning Function ownership transfer;
  it remains non-blocking and locally suppressible.
- Expanded default-enabled `VBA205` warnings to identify ambiguous Excel workbook and worksheet roots: active UI objects, unqualified sheet collections, positional workbook/window access, uncaptured `Workbooks.Open` calls, and `ThisWorkbook` from add-in standard modules. Findings remain non-blocking and can be suppressed locally for intentional interactive macros.
- Added default-enabled real-time `VBA218` warnings for resolved Excel APIs whose exceptional or `Variant/Error` failure contracts are consumed without an appropriate local guard.
- Added default-enabled real-time `VBA216` preflight errors for VBA range expressions that provably mix distinct worksheet roots, plus `VBA217` guidance for implicit-root and unstable last-row calculation patterns.
- Added default-enabled real-time `VBA215` warnings for resolved `Range.Find` and `Range.Replace` calls that omit saved Excel search settings, including support for positional, named, mixed, and multiline calls plus normal rule-specific suppression.
- Fixed scaffolded `XlflowAssert.bas` helpers to restore `On Error` handling immediately after each compatibility probe, so new projects pass the default-enabled `VBA214` analysis without warnings.
- Fixed `VB030` false positives for valid VBA `Array` calls with zero or multiple arguments by modeling its optional argument list as a `ParamArray`.
- Added default-enabled `VBA214` analysis for `On Error Resume Next` scopes that extend beyond one compatibility probe or can exit without restoration. Findings report the scope's start and effective end line; project-local calls remain warning-level and do not block `push` or `run` preflight.
- Strengthened `VBA203` so all paths after a tracked Excel `Application` state change, including early exits and error handlers, must restore the saved prior value. The diagnostic now covers `ScreenUpdating`, `EnableEvents`, `DisplayAlerts`, `Calculation`, `StatusBar`, `Cursor`, `Interactive`, `AskToUpdateLinks`, `AutomationSecurity`, and `CutCopyMode`.
- Added a shared, protocol-neutral static-analysis rule registry for `VB...` and `VBA...` diagnostics, plus the source-only `xlflow rules` command, generated rule catalog, LSP documentation links, and registry-driven VS Code inline-suppression eligibility while preserving existing `disabled_rules`, legacy boolean, and inline suppression behavior.
- Updated `tree-sitter-vba` to v0.11.0 and preserved lint and formatter behavior across its flat multiline-`If` CST: VB014 now runs structural block validation even when the parser accepts fragment nodes, and formatting pairs `if_statement`, `elseif_fragment`, `else_fragment`, and `end_if_fragment` ranges.
- Added a conservative procedure-level VBA control-flow graph shared by batch analysis and LSP snapshots, and moved `VBA204` error-handler fallthrough detection from preceding-text heuristics to normal-flow reachability without changing its public diagnostic contract.
- Added deterministic, provenance-bearing VBA procedure effect summaries with fixed-point propagation across uniquely resolved reachable project-local calls, and updated the existing `VBA203` Push/Pop helper exemption to recognize indirect restores without changing public diagnostics, configuration, or JSON output.

## v0.27.1

- Improved `VB014` parser-recovery diagnostics for likely unclosed VBA blocks. When a missing `End If`, `Next`, `Loop`, `Wend`, `End With`, or `End Select` can be identified confidently, lint, LSP, and push/run preflight now report the unmatched opening line and expected closer; a reliably indented parent closer is highlighted for an unclosed nested block, while ambiguous recovery remains generic.
- Fixed `--wait-timeout` so uncontended workbook coordination metadata work no longer consumes the lock-wait budget.
- Updated `tree-sitter-vba` to v0.10.1, adding support for nested colon-separated single-line control flow, shared `Next` counter lists, and complete single-line `If` statement sequences.

## v0.27.0

- Added `xlflow test --visible` to run GUI-bound VBA integration tests, such as `Application.OnKey` registration, with a visible Excel window without changing the project's `[excel].visible` configuration.
- Refactored the bundled `xlflow` Agent Skill into an orchestration-focused proof loop with dedicated testing, formula, UserForm, UI, debugging, recovery, and structural-analysis references. The Skill now also includes an initial `xlflow --help` discovery rule, a purpose-to-command capability map, a session-first executable quick start, explicit recovery stop conditions, and visual-verification guidance through `export-image` while leaving complete CLI syntax and diagnostics to xlflow help and documentation.
- Fixed `xlflow analyze` `VBA209` false positives for bundled `XlflowUI` functions that return array values.
- Fixed .NET bridge temporary VBA module injection for `run`, `test`, and related form/UI helpers when VBE's **Require Variable Declaration** option pre-populates a new module with `Option Explicit`. Generated code now replaces the initial module content, avoiding duplicate declarations and compile failures.
- Added `xlflow impact <Module.Procedure>` for deterministic, AI-friendly VBA call impact analysis. It reports confirmed direct/transitive callers and callees, cycles, affected modules, source locations, and explicit conservative-resolution uncertainty without opening Excel.
- Added standard LSP Call Hierarchy for confidently resolved project-local VBA procedures. Incoming and outgoing calls reuse the incremental workspace index and current unsaved editor overlays; ambiguous, unresolved, external, built-in-like, dynamic-member, and module-level calls remain excluded, and private procedures stay module-scoped.
- Extended LSP `VB030` argument diagnostics to flag known project-local arrays passed to non-array `Object` parameters, including both `ByVal` and `ByRef` calls, before Excel can surface a runtime type mismatch.
- Added `VB014` parser-compatibility guidance to the bundled Agent Skill so agents distinguish tree-sitter recovery from Excel/VBE compile failures, preserve valid idiomatic VBA, and report compatibility limits without bypassing preflight.
- Added a versioned `xlflow build` manifest to JSON output and as a companion `<output>.build.json` artifact. Build now reports resolved included/excluded components and validation evidence; if only companion publication fails, the validated workbook remains successful with `build_manifest_publish_failed`. `capabilities --json` now also reports whether the normal command path requires Excel.
- Hardened `xlflow build` publication: Excel now builds only in a bridge-owned staging directory beside the requested output, verifies the saved staged artifact after Excel exits, and then uses atomic create or replace publication. Existing artifacts remain untouched on pre-publication failure; unsafe output locks, staging/output-directory failures, and non-atomic replacement fail with structured build errors. Staging cleanup failures preserve the published artifact and report a warning plus cleanup metadata.

## v0.26.1

- Fixed VBA source encoding to use the Windows system ANSI code page (`GetACP()`) instead of a hard-coded `932` when reading exported components and preparing components for import. Non-ASCII source (for example German umlauts and em dashes on a `1252` machine) now round-trips through `pull`/`push` without corruption on non-Japanese locales, while Japanese (`932`) environments are unaffected.
- Added the `xlflow build` CLI contract and deterministic `--dry-run` release-plan output. Non-dry builds now use isolated Excel staging with VBE compilation, validated save/close/process cleanup, atomic output replacement, dirty-session blocking, and recovery quarantine for uncertain cleanup.
- Fixed `.NET` temporary macro runner invocation to qualify the generated runner with its workbook name, preventing Excel error 1004 when another workbook or VBA project is active.

## v0.26.0

- Fixed generated and updated project `.gitignore` files to ignore Excel add-ins (`*.xlam`).
- Fixed macro discovery and CodeLens run actions to recognize runnable no-argument private, public, and friend procedures in worksheet and `ThisWorkbook` document modules, while hiding workbook event procedures. `xlflow run` now reports an unavailable injected harness as `runner_not_invocable` instead of a target-macro failure.
- Added context-aware LSP completion for UserForm YAML specifications under `src/forms/specs`. Completion derives structural keys, control properties, fixed values, built-in control types, ProgIDs, and parent IDs from the shared UserForm contract; it also remains available for common incomplete YAML states and includes authoring snippets. Snapshot-oriented fields are offered only when explicitly typed, and JSON completion remains future work.
- Added type-aware LSP diagnostics for UserForm YAML specifications under `src.forms/specs`. The shared UserForm validator now publishes stable `UFV001`–`UFV014` errors and support-level warnings with precise YAML key/value ranges alongside syntax diagnostic `UFY001`; malformed, invalid-kind, and corrected editor buffers update without reopening while unrelated YAML remains ignored. JSON diagnostics, completion, and Hover documentation remain future work.
- Changed `form new` to omit the snapshot-only `warnings` field from blank authoring specifications, and added a UserForm specification reference covering fields, controls, support levels, validation, and diagnostics.

## v0.25.0

- Added opt-in `VB044` lint diagnostics for local `PROCEDURE_NAME`-style constants whose direct string literals drift from their enclosing `Sub`, `Function`, or `Property` name. The `[lint.procedure_name_constant]` configuration supports standard, class, document, and UserForm modules; the LSP supplies a Quick Fix that updates only the string literal, while `xlflow lint` remains read-only.
- Added opt-in `[vba.line_numbers].enabled` instrumentation for meaningful VBA `Erl` diagnostics: `push` injects fixed-width, space-padded physical line numbers only into temporary import copies, while `pull` strips recognized generated labels to keep tracked source unnumbered. Unsafe existing numeric labels and numeric `GoTo` / `GoSub` / `Resume` targets stop the operation without transformation; no new CLI flags were added.
- Added LSP semantic-token delta responses with stable result IDs, a bounded per-open-document history, and automatic full-response fallback when a delta base is unavailable or not smaller on the wire.
- Changed VBA LSP document synchronization to incremental UTF-16 ranged edits while retaining full-document replacements for client compatibility; document-version snapshots invalidate only the changed document, while semantic-token caches refresh when workspace symbols change.
- Added tree-sitter incremental parsing for open VBA documents. New immutable snapshots parse against an edited clone of the prior tree, preserve in-flight readers of the old tree, safely retain the last valid snapshot for unreconcilable changes, and log incremental/full-fallback outcomes with `--performance-log`.
- Added immutable, document-version-scoped LSP analysis snapshots that share normalized source lines, procedure ranges, source symbols, and semantic-token metadata across requests while preserving open-buffer and UserForm freshness.
- Added opt-in structured LSP performance logging through `xlflow lsp --performance-log`, including operation timing and result metadata for diagnostics and language features.
- Improved LSP semantic token performance by reusing document and workspace symbol data within each request and caching encoded tokens for unchanged document versions.
- Improved LSP responsiveness by caching document source symbols per document version and content, sharing the result across symbols, completion, hover, CodeLens, semantic tokens, and type inference while preserving unsaved-buffer and UserForm freshness.
- Coalesced debounced LSP diagnostics so each open document uses at most one worker, obsolete generations are never published, and closing a document leaves an empty diagnostics result as the final notification.

## v0.24.0

- Added `xlflow capabilities --json`, a versioned, machine-readable projection
  of the central command-coordination registry for VS Code and external
  integrations. The v1 contract publishes stable command IDs, CLI paths, and
  safety/wait/recovery policy metadata without exposing bridge selectors; it is
  advisory and the CLI lock remains authoritative.
- Added Windows cross-process workbook coordination with crash-released
  `LockFileEx` ownership, immediate structured `workbook_busy` diagnostics, and
  guarded atomic owner metadata for conflicting CLI processes and
  WSL-delegated commands.
- Added opt-in `--wait` and `--wait-timeout` workbook coordination with a finite
  30-second default, Ctrl+C cancellation, and structured timeout/cancel errors.
- Added an observational top-level `coordination` section to `session status`,
  including current workbook busy state and guarded public owner metadata when
  available without changing existing session fields or failure behavior.
- Added persistent workbook recovery quarantine for uncertain Excel/VBA
  termination, including atomic per-workbook markers, fail-closed
  `workbook_recovery_required` diagnostics, recovery-aware status/session/process
  output, managed `session stop --discard`, and verified or force
  `recovery clear` workflows that remain distinct from the operating-system
  workbook lock.
- Fixed recovery quarantine edge cases so fatal non-session VBA component
  replacement failures publish recovery metadata, and managed
  `session stop --discard` fails with `session_stop_cleanup_unconfirmed` when
  the recorded Excel process is still running but cannot be reacquired.
- Documented and exhaustively tested UserForm/Designer coordination so migration,
  snapshot, build/apply, image export, form inspection/listing, pull, and push all
  converge on the same canonical workbook lock before Excel or VBIDE starts.
- Changed new-project scaffolds and `module install` to place bundled `Xlflow*.bas` helpers under `src/modules/Xlflow/`; existing root-level helper files are not moved, and `module install` now refuses those legacy collisions rather than creating duplicate VBA components.
- Fixed .NET `push` to stop before importing when Excel cannot remove an existing VBA component and to reject Excel-renamed imports, preventing duplicate modules with a `1` suffix; every removal/import failure poisons a partial session replacement, managed sessions discard the unsafe unsaved state on stop, and external sessions receive owner-correct recovery guidance.
- Fixed .NET bridge workbook persistence so transient `__XLFLOW_MODE__`, related runtime/UI/debug defined names, and generated helper modules are removed before save, including after a timed-out session run or a macro that saves and then edits again, preventing manually opened workbooks from remaining in headless mode or retaining temporary harness code.
- Added non-configurable `VB015` lint/preflight validation for VBA logical lines with more than 24 line continuations, preventing opaque Excel import failures before `push` or `run` opens Excel.
- Added strict reusable UserForm spec validation based on the canonical contract, including unknown-field, type, fixed-value, control-property, parent-reference, and type/ProgID mismatch diagnostics before `form build` opens Excel.
- Fixed `form build` so a UserForm caption is persisted through the VBComponent property path and remains consistent with runtime forms; `form export-image` now captures the actual runtime caption instead of substituting the Designer value.

## v0.23.0

- Added `xlflow form migrate sidecar` for converting imported UserForms from `frm` code-source mode to sidecar code plus Designer specs, and added `xlflow init --userform-code-source sidecar` for opting imported workbooks into the modern UserForm layout.
- Fixed non-executing UserForm Designer snapshots to capture top-level form width and height from VBComponent properties when available.
- Fixed `.NET` UserForm Designer builds so top-level form width and height from sidecar specs are applied through VBComponent properties instead of staying at Excel's default size.

## v0.22.0

- Added configurable automatic backup retention through `[backup.retention]`, disabled by default, with workbook-scoped pruning after successful backup-producing `push` and `rollback` operations.
- Expanded bundled `XlflowAssert.bas` with strict equality, `Null` / `Empty`, numeric tolerance, string, regex, array, `Range.Value2`, and object identity assertions, plus typed assertion failure formatting for terminal and JSON output.
- Added parameterized VBA tests with `@TestCase(...)`, including named cases, per-case `id` / `qualified_name`, source/runtime discovery JSON, exact case filtering, scalar literal validation, and `invalid_test_case` diagnostics.
- Added `@Skip("reason")` and `@Todo("reason")` metadata for VBA tests, including discovery `status_hint`, non-executed `skipped` / `todo` results, separate CLI summary counts, and VS Code Testing API surfacing.
- Added editor annotation completion for xlflow `@Skip(...)` and `@Todo(...)` test metadata alongside `@ExpectedError(...)`.
- Added `@ExpectedError(number[, description[, source]])` metadata for VBA tests, including source/runtime discovery JSON, expected-error execution matching, `observed_error` JSON for expected-error results, and `invalid_test_metadata` diagnostics for malformed annotations.
- Added `xlflow edit sheet add` for live-session worksheet creation, including idempotent `--if-missing` usage and positioned `--before` / `--after` insertion.
- Added `xlflow edit formula` for live-session range formula edits, including R1C1 and A1 formula assignment, event control, optional target-range calculation, and structured edit summaries for AI-agent formula workflows.
- Added `xlflow backup prune` and `xlflow backup delete --backup <id>` for explicit backup cleanup, including dry-run previews, workbook-scoped deletion, invalid/legacy cleanup flags, safe managed-root deletion checks, and structured JSON summaries.
- Added VS Code extension rollback and backup pruning workflows, including backup Quick Pick selection, active-session safeguards, post-rollback pull/inspect actions, failed-push rollback offers, and localized command/menu entries.
- Added VS Code editor support for xlflow VBA documentation comments, including Quick Fix snippet generation from `'''`, Rubberduck `@Description` annotation completions in comments, doc-comment continuation on Enter, and highlighting for `'''` comments and Rubberduck description annotations.
- Added xlflow-style documentation comments to scaffolded `Xlflow*.bas` helper modules so their public APIs show useful Hover and Signature Help documentation.
- Added stable qualified VBA test identifiers (`id` / `qualified_name`) to `xlflow test list --json` and `xlflow test --json`, allowing duplicate procedure names across modules and qualified `xlflow test --filter Module.TestName` selection.
- Added isolated temporary workbook execution for `xlflow test`, including `--isolation none|module|test`, `--no-save`, and JSON `test_run` metadata. Plain non-session test runs now protect the configured workbook by running against `.xlflow/test-runs/<run-id>/` copies.
- Added `xlflow test --fail-fast`, `--max-failures`, and `--rerun-failed`, including `not_run` results for early termination, flaky pass reporting, attempt history, and execution metadata in JSON output.
- Improved backup handling so corrupted backup entries no longer block `backup list`, valid backup JSON now includes `size_bytes`, incomplete backup creation is cleaned up, and failed `.NET` pushes report successfully created pre-push backups.
- Expanded the scaffolded `SampleTests.bas` to demonstrate smoke tags, parameterized `@TestCase(...)`, `@ExpectedError(...)`, `@Todo(...)`, common assertions, and test execution commands without introducing failing sample tests.
- Added first-class `.xlsb` support for Excel COM/VBIDE-backed VBA workflows, including `new`, `init`, source pull/push, sessions, run/test/save, backup/rollback, and UserForm operations, while keeping `.xlsm` as the default project format.
- Added stable `workbook_format_unsupported` failures for `.xlsb` on direct OOXML/file-level features such as `formulas pull`, workbook inspect, workbook cell diff, and pure-Go `pack`.
- Added `.xlam` project creation to `xlflow new`, using Excel add-in file format `55` while keeping `.xlsm` as the default, and documented `.xlam` initialization through `xlflow init`.
- Fixed `.xlam` session reuse in the .NET bridge by resolving open add-in workbooks through direct filename lookup with full-path validation, and by making VBE Compile target activation tolerate add-in workbooks without normal visible workbook windows.

## v0.21.0

- Added conservative VBA keyword and known built-in identifier casing normalization to `xlflow fmt` and LSP document formatting, enabled by default with `[fmt].keyword_casing` and `[fmt].builtin_casing`.
- Added LSP diagnostics for high-signal analyze warnings, including `VBA201`, `VBA204`, `VBA208`, `VBA209`, and `VBA212`.
- Fixed VBA LSP document formatting so incomplete or syntactically invalid buffers are skipped without surfacing an internal parser error notification in VS Code.

## v0.20.0

- Added `xlflow session attach` to adopt an already-open configured workbook as an external xlflow session, and deprecated legacy `xlflow attach --active` validation-only usage.
- Added VS Code extension actions to connect to an already-open workbook from the session menu and open the configured workbook in Excel from the Project view.
- Added onboarding warnings for disabled Excel VBA object model access in `xlflow doctor` and related setup failures, including a real temporary-workbook VBProject probe, plus VS Code prompts when `.bas`, `.cls`, or `.frm` files are not associated with xlflow's `vba` language.
- Fixed `VB009` false positives for valid VBA strings such as the official VBA-JSON `JsonConverter.bas` escaped quote output (`json_Char = "\"""`).
- Fixed VBA LSP diagnostics so `Me` is recognized as the current instance in UserForm, workbook, sheet, class, and non-xlflow fallback modules, preventing false `VB029` undeclared warnings for sheet code such as `Me.Rows(...)`.

## v0.19.0

- Added `xlflow formulas pull` to extract worksheet formulas and defined names from `.xlsx` / `.xlsm` files into deterministic region-based JSONL snapshots without launching Excel, including standalone `--src` and `--out` options, region dependency indexes, and parse status summaries.
- Added `xlflow formulas inspect` to summarize formula snapshots, list sheet/range regions, locate a cell's formula region, expand supported R1C1 patterns, and emit agent-friendly JSON.
- Added `xlflow pull --formulas` to refresh the default `formulas/` snapshot after a successful VBA pull.
- Added formula snapshot guidance to the bundled `xlflow` Agent Skill so AI agents know when to inspect `formulas/` outputs before changing VBA or workbook layout.

## v0.18.0

- Improved human-readable CLI output with clearer sections, status markers, warnings/hints, and table-style summaries while preserving `--json` contracts.
- Added `xlflow run --push` to import edited VBA source into the configured workbook before running a macro.
- Improved `xlflow run` macro-failure diagnostics to suggest `xlflow push` / `xlflow run --push` when source files are newer than the saved workbook.
- Enabled `VB020` unused local variable warnings by default; projects can opt out with `[lint].disabled_rules = ["VB020"]`.
- Updated generated `xlflow.toml` files to show how to opt out of `VB020` and how to opt in to heavier project-wide rules such as `VB021` unused private procedures.
- Improved `VB020` unused local variable detection so write-only assignments no longer count as variable references.
- Fixed VBA LSP diagnostics so `VB020` unused local variable warnings appear in editor diagnostics for the current buffer.
- Added VS Code Quick Fix actions for xlflow diagnostics to insert line-level suppression comments.
- Fixed `.NET` `xlflow run --interactive` so native VBA UI such as `MsgBox` is left for the user to dismiss instead of being misreported as `macro_failed`.
- Fixed `.NET` Excel cleanup so direct `run`/`test` executions and `session stop` do not leave owned Excel processes behind after successful commands.

## v0.17.0

- Updated `xlflow doctor` to run project-independent diagnostics successfully even when `xlflow.toml` is missing, with warnings and setup hints instead of a config failure.
- Added `xlflow update check` for structured GitHub Release update checks, and wired the VS Code extension to notify users when the installed xlflow CLI is behind the latest release.
- Added `xlflow type db status/init/refresh/clean` for global generated TypeLib databases, with an initial Excel TypeLib importer feeding LSP type intelligence.
- Added AST-aware VBA operator spacing to `xlflow fmt`, enabled by default and configurable with `[fmt].operator_spacing`.
- Added AST-aware VBA declaration spacing to `xlflow fmt`, enabled by default and configurable with `[fmt].declaration_spacing`.
- Added conservative VBA LSP `prepareRename` and `rename` support for high-confidence local, private module, private procedure, and label symbols while refusing host, TypeLib, public API, UserForm/event, ambiguous, and unresolved targets.
- Updated `xlflow lsp` to load generated TypeLib databases when present while continuing to work with only the embedded built-in database.
- Added best-effort generated TypeLib DB initialization after successful `new` and `init`; failures are reported as warnings and do not fail project creation.
- Extended generated TypeLib databases with registry-derived ProgID mappings and `--library all`, improving LSP `CreateObject("...")` late-binding inference for installed Excel, Scripting, ADODB, MSForms, Office, and VBIDE libraries.
- Changed `xlflow type db refresh` to always regenerate the generated TypeLib database; `--force` remains accepted for compatibility but is no longer required.
- Updated `xlflow doctor` to report generated TypeLib DB status and suggest initialization or refresh when the global DB is missing or stale.
- Added best-effort generated TypeLib DB initialization when `xlflow lsp --stdio` or `xlflow lsp --check` starts and the global DB is missing or stale.
- Hardened generated TypeLib DB clean/refresh behavior to reject unsafe clean targets, avoid loading stale generated files outside the manifest, and keep best-effort multi-library imports from failing the whole run when one TypeLib cannot be imported.
- Updated the VS Code extension to avoid passing the default `.xlflow/lsp.log` path in non-xlflow workspaces, so syntax/LSP-only users do not get workspace log files unless they configure one.
- Updated the VS Code extension to hide LSP CodeLens run actions in non-xlflow workspaces.
- Fixed LSP ProgID completions so `CreateObject(`, `CreateObject "..."`, and `CreateObject(Class:=...)` contexts surface late-binding candidates instead of requiring an already-open string literal.
- Improved LSP ProgID completion ranking and details by prioritizing version-independent ProgIDs and labeling versioned ProgIDs such as `Excel.Application.16` or `Forms.CommandButton.1`.
- Improved VBA LSP intelligence for common Excel idioms, including With-relative call-chain signature help, collection default-member signatures such as `ListObjects(1)`, multi-line signature help across `_` continuations, named-argument completions such as `Destination:=`, and `WScript.Shell` / `VBScript.RegExp` `CreateObject` inference.
- Added high-confidence TypeLib-powered VBA LSP diagnostics for unknown concrete members, close-name suggestions, read-only/write-only property misuse, `Set` misuse, incompatible object assignments, and no-return method value use.
- Expanded VBA LSP top-level expression completions with `Set ... = New`, `Nothing`, object-producing built-ins such as `GetObject`, and common VBA `Is*`/type-inspection functions including signature help.
- Expanded the curated VBA standard library database with string, date/time, math, conversion, file-system, interaction, and financial functions plus common `vb*` constants for completion and signature help.
- Improved VBA formatting so explicit line-continuation tails are indented one additional level while preserving existing line-number alignment behavior.
- Added `VB032` lint/LSP/preflight validation for repeated `?` Debug.Print shorthand such as `?? "hoge"`, reporting it before Excel/VBE interaction.

## v0.16.1

- Fixed `VB029` false positives for module-level declarations inside `#If ... #Else ... #End If` conditional compilation blocks.
- Fixed `VB029` false positives for Excel member chains such as `Cells(ws.Rows.Count, "A").End(xlUp).Row`, where string or numeric arguments were mistaken for undeclared receiver identifiers.

## v0.16.0

- Removed the legacy PowerShell Excel bridge for v0.16.0. The only supported bridge modes are now `auto` and `dotnet`; `--bridge powershell`, `XLFLOW_EXCEL_BRIDGE=powershell`, and `[excel].bridge = "powershell"` now fail with bridge-mode/configuration errors instead of emitting a deprecation warning.
- Added source-only `xlflow module new` and `xlflow form new` scaffolding commands for standard modules, class modules, and sidecar UserForms.
- Added source-only `xlflow module remove` and `xlflow module rename` commands for safe standard-module, class-module, and UserForm source mutations before the next `xlflow push`.
- Added explicit unknown-command reporting so mistyped commands print a stderr error with help/suggestions, and `xlflow --json <unknown-command>` returns a structured `unknown_command` failure.
- Added LSP CodeLens support for runnable no-argument VBA `Sub` procedures, including `Run` and `Run Test` actions backed by in-memory editor buffers.
- Added `xlflow test list --json` for source-only VBA test discovery, enabling editor integrations to discover tests without parsing VBA in TypeScript or opening Excel.
- Clarified the CLI JSON contract for editor integrations, including single-document stdout output and inactive `session status --json` payloads with `session.active=false`.
- Added non-configurable `VB031` lint/preflight validation requiring standard `.bas` modules to include `Attribute VB_Name`.
- Fixed VBA LSP diagnostics so the built-in `Err` object is recognized as a global, preventing false `VBA029` undeclared warnings for calls such as `Err.Raise`.

## v0.15.0

- Added initial VBA LSP signature help and argument diagnostics for common project procedures and built-in VBA/COM members, including active parameter tracking and argument-count warnings.
- Improved VBA LSP signature help for parenless calls so typing a space after calls such as `dict.Add` can show argument hints and early argument-count diagnostics.
- Expanded built-in VBA/COM signature metadata for common VBA functions, Excel range/workbook methods, WorksheetFunction calls, Scripting.FileSystemObject/TextStream, and ADODB calls used by LSP signature help and argument diagnostics.
- Hardened LSP argument diagnostics to avoid declaration-line false positives, improved diagnostic method names for signatures with return types, and documented manual signature-help smoke checks for the VS Code dev client.
- Improved VBA LSP completion and diagnostics for E2E smoke scenarios, including namespace type completion such as `Excel.`, scoped inferred member completion for `dict.`, `amountRange.`, and `rs.`, built-in completions such as `True`, `CStr`, `Now`, `Debug.Print`, and `ByVal`, With-block signature help for `.Offset(`, and out-of-scope member receiver diagnostics.
- Fixed VBA LSP member completion inside nested call expressions such as `CStr(dict.` and after With-relative call chains such as `.Offset(1,0).`.
- Fixed VBA LSP module declaration snippets so `Option Explicit` is not suggested again on the next line after it already exists.
- Suppressed empty-prefix VBA LSP completions on blank module-level lines after existing content, preventing the completion list from reopening immediately after `Option Explicit`.
- Added LSP document formatting support so VS Code Format Document can call the same VBA formatter engine used by `xlflow fmt` and receive full-document `TextEdit` results for `.bas` and `.cls` buffers.
- Improved VBA hover display with member signatures, canonical receiver types, and source/provenance notes for declarations, inferred object types, built-in globals, UserForm controls, and built-in object model members.
- Added context-aware ProgID completion inside `CreateObject("...")` while suppressing unrelated completions in ordinary string literals.
- Added active `With` block receiver tracking for VBA hover and member completion, including nested `With .Member` blocks.
- Fixed VBA statement snippets so an already completed declaration such as `Option Explicit` is not immediately suggested again.
- Expanded VBA type inference so `Set target = <known expression>` propagates the right-hand expression type into hover and completion, including method-return chains such as `FileSystemObject.OpenTextFile`.
- Strengthened Excel table collection metadata and resolution tests for `ListObjects(...).ListColumns(...).DataBodyRange` chains, including Japanese table and column names.
- Added Excel PivotTable/PivotField and Shape/TextFrame metadata so LSP hover and completion can resolve chains such as `PivotTables(...).PivotFields(...).DataRange` and `Shapes(...).TextFrame.Characters.Text`.
- Added practical `Sheets(...)` inference so worksheet-like member chains such as `Sheets("Input").Range("A1")` and `ThisWorkbook.Sheets("Input").ListObjects(...)` resolve as worksheet operations without changing the underlying `Excel.Sheets` database type.
- Expanded practical chain coverage for `FileSystemObject.OpenTextFile`, `Application.Workbooks.Open`, workbook worksheet collections, table ranges, pivot fields, and shape text frames.
- Added context-aware completion for `Call ...` and `Set x = ...`, limiting suggestions to callable symbols and object-producing expressions respectively.
- Added reusable `xlflow lsp --stdio` VBA language server support with full-document synchronization, diagnostics, document/workspace symbols, definition lookup, references, hover, completion, and a practical built-in VBA/COM type database for common Excel, MSForms, Scripting, ADODB, VBIDE, Office, and VBA constant metadata.
- Fixed LSP document symbols so incomplete VBA declarations do not return empty symbol names that VS Code rejects while editing.
- Added `.` as an LSP completion trigger character so VS Code requests member completions such as `Range("A1").Font.Color` while typing.
- Added built-in `VBA.Collection` metadata so LSP hover and member completions resolve `Dim result As Collection` and `Set result = New Collection` correctly.
- Fixed LSP type inference to prefer the nearest in-scope VBA declaration before the cursor, avoiding stale same-name declarations such as `result As Boolean` overriding a local `result As Collection`.
- Added LSP completions for module-qualified VBA procedure calls such as `Utils.BuildName` after typing `Utils.`.
- Added module-level VBA declaration snippet completions such as `Public Sub`, `Public Function`, `Dim`, `Const`, `Type`, and `Enum` while typing at the top level of a module.
- Fixed LSP document symbols for empty or incomplete VBA files so VS Code does not reject module symbols whose selection range exceeds the source range, and added identifier trigger characters so declaration snippets appear while typing.
- Fixed module-level declaration snippets so multi-word prefixes such as `Public S` are completed by replacing the typed declaration prefix instead of disappearing after a modifier is typed.
- Fixed LSP completion visibility so `Private` declarations from other modules, including `Private Const`, are not suggested as cross-module candidates.
- Added a procedure-local `Dim` snippet completion and `VB029` diagnostics for undeclared assignment targets or loop control variables when `Option Explicit` is present.
- Added VBA LSP type-position completions for declarations such as `Dim ws As Workbook`, `Function Foo() As String`, and `Set dict = New Dictionary`, including built-in VBA types, COM type aliases, and project class modules.
- Tuned VBA LSP completion and editing behavior by limiting server-side trigger characters to `.`, keeping procedure-local completion candidates scoped to the current procedure, using UTF-16 symbol selection ranges, and debouncing diagnostics after document changes.
- Added an LSP workspace symbol cache for saved source files plus open-document overlays, reducing repeated full-project symbol indexing during completion, hover, definition, and workspace symbol requests.
- Improved VBA LSP definition and reference resolution for procedure-local variables and constants so same-name locals in other procedures are no longer returned for the current local scope.
- Added VBA parameter symbols so LSP definition and reference lookup can resolve procedure arguments within the current procedure scope.
- Improved VBA LSP hover for local symbols and parameters by reusing scoped definition lookup and avoiding type inference from later declarations.
- Added UserForm `.frm` control extraction for VBA LSP intelligence, enabling hover, completion, and definition support for controls such as `Me.txtName.Text` and `Me.Controls("txtName").Text` without opening Excel.
- Expanded the built-in Excel VBA/COM type database with common formatting and worksheet helper objects such as `Excel.Font`, `Excel.Interior`, `Excel.Borders`, `Excel.Validation`, `Excel.Hyperlinks`, `Excel.PageSetup`, `Excel.AutoFilter`, `Excel.Sort`, and `Excel.WorksheetFunction`.
- Expanded built-in Excel constant metadata for common formatting, border, alignment, page orientation, and sort constants, and included enum group information in constant hover output.
- Updated LSP diagnostics to reuse the same file-local VBA lint rules as `xlflow lint` for unsaved editor buffers, including stable `VB...` diagnostic codes and diagnostic clearing when issues are fixed.
- Hardened LSP file URI and range handling for Windows paths, UNC paths, escaped Japanese paths, and UTF-16 diagnostic positions after non-ASCII text.
- Fixed LSP workspace symbols so an open editor buffer hides stale filesystem symbols for the same module, preserving the in-memory document priority used by definition and reference features.
- Updated `tree-sitter-vba` to v0.8.1 and adapted call extraction and lint member-access checks to the new stable `receiver` / `member` / `arguments` AST fields.
- Deprecated the legacy PowerShell bridge for v0.15.0. Windows `auto` bridge mode now uses the `.NET` bridge without falling back to PowerShell; explicit `--bridge powershell`, `XLFLOW_EXCEL_BRIDGE=powershell`, and `[excel].bridge = "powershell"` remain available only as deprecated opt-ins and emit `powershell_bridge_deprecated`. PowerShell bridge removal is planned for v0.16.0.
- Fixed `xlflow analyze` false positives for `VBA209` array element and UDT-array member assignments, clarified `VBA204` fallthrough guidance, and recognized paired Push/Pop `Application` state restore helpers for `VBA203`.
- Extended experimental `xlflow pack` to update an existing UserForm's code-behind when the form already exists in the template (ADR-0012 Stage 2), honoring `[userform].code_source`: `frm` reads the code from the `.frm`, while `sidecar` (the default) reads it from `src/forms/code/<FormName>.bas` and merges it in memory without writing the source tree. The form's designer storage is carried through from the template byte-for-byte and `.frx` is not read, so layout is preserved but not authored; a `.frm` whose form is not in the template fails loudly with `pack_userform_generation_unsupported`, and a sidecar carrying `Attribute VB_*` headers or with no matching `.frm` fails with `pack_ambiguous_layout`. See `docs/specs/pack-command.md`.

## v0.14.1

- Improved `xlflow pack` protected-project detection: it now reads the CMG `ProjectProtectionState` bits (MS-OVBA §2.3.1.15) instead of a DPB password-length heuristic, so protected and unprotected projects are classified by the spec-defined signal rather than a corpus-calibrated threshold.
- Added `.NET doctor` diagnostics for the Windows systemprofile Desktop directories required by non-interactive Excel COM workbook automation. Missing directories now return `systemprofile_desktop_missing` with instructions to create both `System32` and `SysWOW64` Desktop paths, while permission-denied inspection results are reported as warnings instead of false missing-directory failures. `xlflow doctor` remains lightweight by default, while the new `--workbook` option opens the configured workbook and reports `workbook_openable`.

## v0.14.0

- Added inline VBA suppression comments for lint and analyze diagnostics, supporting `xlflow:disable-next-line <ID>` and `xlflow:disable-line <ID>` with stable IDs such as `VB002` and `VBA205`, plus warnings for unknown, unsupported, or unused suppressions. Preflight-blocking errors remain unsuppressible.
- Documented COM cleanup best practices for VBA tests that open external workbooks, including `Close` plus `Set ... = Nothing` to avoid file locks during test hooks.
- Fixed test and macro discovery so Unicode VBA procedure names such as Japanese `Test*` and `*_Test` names are recognized by both PowerShell and `.NET` bridges.
- Added experimental `xlflow pack`, a pure-Go, cross-platform command that builds an `.xlsm` artifact from the source tree plus a workbook template without Excel. It regenerates `xl/vbaProject.bin` from `.bas`/`.cls` sources and replaces only that single zip entry, leaving the rest of the workbook untouched. Gated behind `--experimental`; supports standard, class, and unambiguous document modules, carries existing UserForm designer streams through byte-for-byte, and performs no VBE compile or runtime validation (every run reports `pack.vbe_validation = "not_performed"` and a `vbe_validation_skipped` warning). Fails loudly on protected or signed projects, UserForm generation, ambiguous layouts, active sessions, and in-place overwrite of the template or configured workbook. See `docs/specs/pack-command.md` and ADR-0012.
- Updated `tree-sitter-vba` to v0.7.0 and removed `xlflow fmt` parser-workaround fallback for legacy numbered comments, colon-separated block lines, and valid line-continuation forms now handled by the grammar.
- Refactored `xlflow fmt` to use `tree-sitter-vba` structure-aware indentation for supported VBA blocks while preserving comments, strings, attributes, line continuations, line-number workflows, and `.frm` skip behavior.
- Added `[lint].disabled_rules` and `[analyze].disabled_rules` for disabling configurable source feedback rules by stable diagnostic ID, with compatibility warnings for legacy per-rule booleans.
- Refactored `xlflow lint` to use `tree-sitter-vba` AST-backed checks for core declaration, member-access, and local code-shape rules, including per-declarator implicit `Variant` diagnostics and parser recovery findings.
- Refactored `xlflow analyze` to use `tree-sitter-vba` AST-backed procedure context and added runtime-risk findings for `Range.Find` `Nothing` guards, object initialization, Application state restore, error-handler fallthrough, unqualified Excel object access, ByRef mismatch candidates, Dictionary/Collection guards, `ReDim Preserve`, object/array comparisons, function return paths, and expanded Excel member mismatches.
- Documented the full `xlflow lint` rule list on the command page, including `VB001` through `VB014` codes and severity levels.
- Added `xlflow inspect calls`, a source-only tree-sitter-vba call-site extractor for exported VBA files with caller context, argument summaries, source ranges, conservative project-symbol resolution, JSON output, and compact grouped text output.
- Added `xlflow inspect symbols`, a source-only tree-sitter-vba symbol indexer for exported `.bas`, `.cls`, and `.frm` VBA files with JSON and compact outline output.
- Updated `xlflow inspect symbols` for the tree-sitter-vba 0.6.0 declaration node shape changes, including split property and declare nodes.
- Added `VB028` source preflight blocking for bare `MsgBox` / `InputBox` calls when `XlflowUI.bas` is present, so `push` fails before Excel opens with guidance to use `XlflowUI` wrappers or explicit `VBA.Interaction.*` native dialogs.

## v0.13.1

- Fixed `xlflow form snapshot` so Designer snapshots no longer require executing an injected helper macro, avoiding Trust Center / Insider Beta Office failures that blocked temporary macro workbooks from running.
- Fixed `.NET` and PowerShell Designer inspection to recover concrete UserForm control types from COM metadata when `ProgId` is unavailable, so snapshots no longer persist generic `__ComObject` / `Control` types for standard MSForms controls.
- Fixed `.NET` Designer inspection for controls such as `TabStrip` that do not expose a `Controls` collection, preventing `DISP_E_UNKNOWNNAME` failures when snapshotting forms that contain a broad set of MSForms controls.

## v0.13.0

- Added WSL development support that delegates Excel-related commands to Windows `xlflow.exe`, translates Windows-mounted project paths, preserves command streams and exit codes, and extends `doctor` with WSL/Windows diagnostics. Linux x64 release archives are now published for the WSL frontend.
- Added a GitHub Pages-hosted WSL/Linux frontend installer at `https://harumiweb.github.io/xlflow/install.sh`, including one-line `curl | sh` install guidance and `--uninstall` support.
- Added `task wsl-install`, `task wsl-uninstall`, and `task uninstall` helpers for installing or removing local Go bin xlflow binaries during delegation testing.
- Added a GitHub Pages-hosted PowerShell installer at `https://harumiweb.github.io/xlflow/install.ps1`, including review-first safer install guidance, one-line quick install guidance, and `-Action uninstall` support that removes `%LOCALAPPDATA%\xlflow` and its user PATH entry.
- Hardened `xlflow-excel-bridge.exe` direct startup so no-arg, help, version, and invalid launches exit immediately with clear output, while `xlflow.exe` uses an explicit internal run flag before starting the actual bridge runtime.

## v0.12.2

- Fix .NET bridge VBA export decoding for non-ASCII pull sources

## v0.12.1

- Fixed `.NET` bridge stdin/stdout JSON transport on Windows to use explicit UTF-8 streams, preventing mojibake and invalid bridge JSON when project, workbook, or session paths contain Japanese or other non-ASCII characters.

## v0.12.0

- Fixed: Add support for detecting implicit variants inside user-defined types (UDTs) in linter
- Reduced the default `xlflow run --json` failure payload for AI-agent and normal VBA debugging loops. The default run JSON now promotes the best available `location` and `suggestion` to top-level fields and hides verbose workbook/bridge/runtime diagnostics, dialog snapshots, and location-capture metadata unless `--verbose` is specified.
- Fixed `.NET` bridge macro runs so Excel is stabilized and the STA message loop is pumped around `Application.Run`, improving reliability for formatting/layout operations such as `Range.Interior.Color`, `Range.Clear`, row height updates, and protection state reads. Fatal COM/RPC failures such as `0x800706BE` now return `excel_com_rpc_failure` with `h_result` and run diagnostics, and live sessions are marked poisoned instead of being silently reused.
- Added best-effort `.NET` VBE selection diagnostics for suppressed compile/runtime dialogs in `xlflow run --bridge dotnet --json` and compile failures in `xlflow push`, including selected component, procedure, source path, source-file line range, selected line text, and non-fatal capture-attempt metadata when Excel exposes it.
- Improved `.NET` dialog watcher button diagnostics and action selection by capturing Win32 button `access_key`, `control_id`, and `enabled` metadata. VBA runtime suppression now prefers accelerator keys such as `D` for Debug and `E` for End before localized text fallback, improving tolerance for non-English Excel/VBE UI.
- Fixed `.NET` VBE runtime location capture after `xlflow session start` so the first failing `run` no longer reports stale module header lines such as `Option Explicit` before VBE has moved the selection to the actual error line.
- Removed the legacy runtime-debug command surface completely. VBA-internal debugging is now documented around `XlflowDebug.Log`, `xlflow run --json`, structured diagnostics, and `Erl`/line-number workflows. Legacy `XlflowLog` / `XlflowSetTraceFile` usage is now treated as removed API surface in source analysis and preflight guidance.
- Added explicit VBA line-number operations to `xlflow fmt` via `--line-numbers preserve|add|remove|renumber`, including conservative ambiguity warnings for numeric-label control flow and structured JSON summary fields under `output.line_numbers`.
- Fixed `xlflow fmt --line-numbers add` so it no longer numbers `Select Case`, `Case` / `Case Else`, or `End Select` control lines, avoiding VBA compile failures when the first `Case` in a select block is numbered.
- Fixed `xlflow fmt --line-numbers add` so explicit VBA line-continuation statements only number their first physical line; continuation tail lines now stay unnumbered to avoid compile failures.
- Added a dedicated xlflow agent debugging reference at `internal/agentskill/templates/xlflow/references/debugging.md`, documenting the preferred workflow: inspect `run` diagnostics first, then use `fmt --line-numbers add` plus targeted `XlflowDebug.Log` only when the default error metadata is not enough.

## v0.11.0

- Added native `.NET` bridge support for the remaining Windows workbook commands: `xlflow new`, `session start|status|save|stop`, `attach --active`, `runner install|status|remove`, `list forms`, `ui button add|list|remove`, and `edit cell|range|rows|columns` with explicit `--bridge dotnet --json`.
- Packaged the `.NET` Excel bridge into Windows release ZIPs as `xlflow-excel-bridge.exe` beside `xlflow.exe`, while documenting AppLocker, WDAC, AV, and unsigned-executable caveats for managed Windows environments.
- Added native `.NET` bridge support for `xlflow test --bridge dotnet --json`, enabling VBA test discovery and execution through the .NET bridge. Supports `Test*`/`*_Test` naming, `@Tag("...")` annotations, `BeforeAll`/`AfterAll`/`BeforeEach`/`AfterEach` hooks, inconclusive detection (`vbObjectError + 516`), runtime injection, UI/debug stream helpers, and session-aware workflow. Auto mode keeps the existing PowerShell behavior; use `--bridge dotnet` explicitly to route through the .NET bridge.
- Enhanced `xlflow run --bridge dotnet` with MsgBox/InputBox/FileDialog response injection (`--msgbox`, `--inputbox`, `--filedialog`), UI stream pipe support (`--ui-stream`), and `__XLFLOW_DEBUG_PIPE__` injection for `XlflowDebug.Log` transport. Previously these options were rejected by the .NET bridge; they are now fully supported with the same behavior as the PowerShell bridge.
- Fixed `.NET` runtime injection cleanup so partial defined-name injection is rolled back and execution aborts when injection cannot be completed.
- Added native `.NET` bridge support for `xlflow macros --bridge dotnet --json` and `xlflow run Module1.Main --bridge dotnet --json`, enabling macro discovery and execution through the .NET Excel bridge without PowerShell. Supports typed arguments including finite invariant-culture `double` values, fully qualified macro names, save/no-save/save-as, timeout, session attachment, and structured error handling for `macro_failed`, `macro_not_found`, and `macro_disabled`. Auto mode keeps the existing PowerShell behavior for macros/run; use `--bridge dotnet` explicitly to route through the .NET bridge.
- Added a reusable `.NET` Excel/VBE dialog watcher that captures runtime, compile, MsgBox, InputBox, and FileDialog snapshots with Win32/UI Automation identity metadata. Runtime error dialogs are suppressed without requiring Excel focus, and unattended runs prefer End over Debug to avoid leaving VBE in break mode.
- Added native `.NET` bridge support for `xlflow pull --bridge dotnet --json` and `xlflow push --bridge dotnet --json`, enabling VBA component export/import through the .NET Excel bridge without PowerShell. Auto mode keeps the existing PowerShell behavior for pull/push; use `--bridge dotnet` explicitly to route through the .NET bridge.
- Added native `.NET` bridge support for runner-backed `xlflow inspect workbook|sheets|range --session --bridge dotnet --json` and `xlflow process list|cleanup --bridge dotnet --json`, including `--bridge auto` fallback from unsupported/runtime/protocol `.NET` failures back to PowerShell for supported commands.
- Added native `.NET` `xlflow doctor --bridge dotnet --json` diagnostics for runtime and Excel COM probing, plus documentation clarifying that top-level `bridge` metadata remains provider-specific between PowerShell and `.NET` bridges.
- Added structured COM error fields (`h_result`, `details`) to `xlflow doctor --bridge dotnet --json` error output. COM activation failures now include the HRESULT hex code and exception details alongside the error message.
- Added an Excel bridge provider abstraction in Go, moved PowerShell invocation behind `PowerShellProvider`, and added bridge selection via persistent `--bridge`, `XLFLOW_EXCEL_BRIDGE`, and `[excel].bridge` while keeping `auto` on the existing PowerShell behavior for now.
- Added `xlflow fmt` as a conservative, non-destructive VBA source formatter for `.bas` and `.cls` files. Supports `--write`, `--check`, `--diff`, `--json`, and `--stdin` modes. The formatter uses 4-space indentation, strips trailing whitespace, normalizes blank lines, preserves class module metadata, and is idempotent. Typical workflow: `fmt -> lint -> push -> run/test`.
- Refined the interactive `xlflow new` / `init` welcome screen with a new `Welcome to` heading, a command reference URL, and softer muted version/info text below the ASCII logo.
- Hardened the bundled TAKT orchestra, PR review, and issue bug workflows with explicit verification, audit-triage, and release-gate handling, broader loop monitoring around remediation and final audit, and clearer guidance to treat allowed untracked files and auto-staging state as non-blocking.
- Added `xlflow process list` to enumerate all local Excel processes with PID and open-workbook status.
- Added `xlflow process cleanup <pid>`, `xlflow process cleanup --auto`, and `xlflow process cleanup --all [--yes]` for safe and forceful Excel process termination. `--auto` targets only workbook-free processes; `--all` is a destructive force-stop of all local Excel instances with mandatory interactive confirmation or `--yes`.
- Fixed `XlflowDebug.bas` helper module to stop forwarding `Log`'s `ParamArray` into a secondary helper procedure, preventing VBA compile/runtime failures such as "Sub または Function が定義されていません" and "ParamArray の使い方が適切ではありません" in some hosts.
- Fixed `.NET` `xlflow run` compile-dialog handling so VBE compile errors that surface during macro invocation are suppressed, returned as structured `vba_compile_failed` / `compile_vba` diagnostics, and no longer block unattended workflows.
- Fixed `.NET` `xlflow push` so imported VBA is VBE-compiled before saving or updating source fingerprints, matching the legacy PowerShell bridge behavior and returning structured `vba_compile_failed` / `compile_vba` diagnostics for broken source.

## v0.10.0

- Fixed `xlflow run --diagnostic` compile watcher to return structured `vba_compile_failed` errors when the VBE compile command control cannot be found, instead of silently reclassifying the failure as `vbide_access_denied`.
- Improved runtime dialog capture for `xlflow run --diagnostic` so break-mode inspection prefers user-code lines over temporary `XlflowRun_*` helpers, and the runtime macro runner now executes in a disposable child PowerShell process so break-mode resets do not leave the parent CLI hung.
- Fixed `xlflow run --diagnostic` VBE compile preflight to locate `Compile VBAProject` from the VBE menu bar (`Id = 578`) instead of assuming the Debug toolbar contains it, and to treat a disabled compile command as "already compiled" rather than a hard failure.
- Fixed `xlflow ui button add` so it auto-reuses a matching live session workbook when `.xlflow/session.json` points at the configured workbook, preventing the Excel SaveAs dialog that previously appeared when a session was active.
- Extended `ui button add`, `ui button list`, and `ui button remove` to use the shared session-aware workbook open helper and explicit save/release cleanup, matching the behavior of `push`, `pull`, `run`, and other workbook-backed commands.
- Added `xlflow status` and `xlflow status --json` as a read-only project-level command that shows project, source, workbook, and session state in one output. Source freshness is a heuristic based on file mtimes; the command does not modify workbook files, source files, or `.xlflow/state`. `workbook_saved` is now derived from `save_required` instead of `dirty` to avoid contradictory results when the session probe reports `save_required=true` but `dirty` is unknown; baseline `session` payload now always includes `running`, `workbook_open`, and `metadata` for schema stability.
- Added `xlflow init --with-module` so imported projects can immediately receive bundled runtime helper modules and sync them back into the copied workbook.
- Added `xlflow module install [--push]` so existing xlflow projects can install bundled helper modules on demand without rerunning `new`.
- Removed `--keepalive` / `--keepalive-interval` from Excel COM-backed commands and the final `XLFLOW_DONE` marker; interactive stderr now uses spinner progress where available, while non-interactive runs fall back to line-oriented progress and streamed UI/debug stderr output suppresses separate progress frames.
- Added XlflowUI module with MsgBox and InputBox wrappers to handle user prompts.
- Extended XlflowUI with headless-safe file dialog wrappers for `Application.GetOpenFilename`, `Application.GetSaveAsFilename`, open `Application.FileDialog`, and folder picker flows, plus repeated `--filedialog <kind>:<dialog-id>=<value>` CLI responses for `run` and `test`.
- Added `--ui-stream` for `xlflow run` and `xlflow test`, streaming resolved headless `XlflowUI` dialog events to stderr in real time while preserving JSON stdout and returning final `ui.events` payloads plus human-readable `UI` summaries.
- Added scaffolded `XlflowDebug` helper support so explicit `XlflowDebug.Log` calls stream to stderr and final top-level `debug` payloads during `xlflow run` and `xlflow test` without a separate CLI flag, including direct and fast run paths.
- Updated run.ps1 and test.ps1 to accept MsgBoxResponsesJSON and InputResponsesJSON parameters.
- Added explanatory comments to scaffolded `XlflowRuntime.bas`, `XlflowUI.bas`, and `XlflowAssert.bas` so workbook authors can adopt the helper modules more easily.
- Added explicit live-session inspect mode for `inspect workbook`, `inspect sheets`, `inspect range`, `inspect used-range`, and `inspect cell` via `--session`, plus explicit `live_session` target metadata and saved-file warnings that point callers to live-session inspect when disk may be stale.
- Added runtime-aware execution mode injection for `run` and `test`, plus the scaffolded `XlflowRuntime` VBA helper for branching between interactive, headless, agent, CI, and test execution contexts.
- Enhanced `xlflow macros --json` output with `component_type`, `visibility`, `has_parameters`, `runnable`, `reason_not_runnable`, and `run_command` fields per macro so AI agents and users can choose the correct entrypoint without guessing.
- Added `default_entry` and `suggestions` fields to `xlflow macros --json` output, surfaced from `project.entry` in `xlflow.toml` and resolved against discovered runnable macros.
- Added `--runnable` flag to `xlflow macros` to filter the output to only directly runnable procedures.

## v0.9.0

- Added winget release publishing so GoReleaser can generate the `HarumiWeb.Xlflow` manifest and push it to the `harumiWeb/winget-pkgs` fork for upstream submission.
- Updated `xlflow new` to bootstrap the workbook/source sync automatically by pushing scaffolded VBA into the new workbook before the command reports success, and added placeholder `src/workbook/ThisWorkbook.bas` / `Sheet1.bas` files with `Option Explicit` for new projects.
- Updated `xlflow init` to bootstrap source sync automatically by pulling VBA from the copied workbook into `src/`.
- Added first-class workbook rollback support with `xlflow backup list` and `xlflow rollback`, including metadata-backed workbook-file backups under `.xlflow/backups/<backup-id>/`, automatic safety backups before restore, and session-aware guards that refuse rollback while the target workbook is open in an active xlflow session.
- Changed default `push` backups from component-export snapshots to rollback-capable workbook snapshots, and updated the CLI/docs surface, JSON output, and VitePress command/concept pages to reflect the new backup and recovery workflow.

## v0.8.1

- Fixed `xlflow inspect form <name> --designer --session` so normal designer inspection no longer takes the strict temporary-workbook path, reducing the sample `space-invader` session inspection from about one minute to a few seconds.
- Corrected PowerShell boolean parsing and case-insensitive variable handling around the `StrictDesigner` flag, preventing `"False"` string values from being treated as truthy.
- Hardened UserForm runtime cleanup guards in `inspect form` and `form export-image` so null runtime workbook state does not trigger unnecessary Excel COM cleanup and finalizer waits.

## v0.8.0

- Completed the UserForm feature set for issue #25 across phase 1 through phase 7, including explicit UserForm warnings in core workbook flows, `xlflow list forms`, `inspect form` for designer/runtime/both, `form snapshot`, and experimental runtime image export.
- Hardened `form export-image` for real Excel GUI behavior by repairing generic runtime captions from designer state, choosing the correct monitor-relative work area instead of forcing the primary screen, using DPI-aware capture sizing, and trimming capture artifacts so the exported PNG matches the visible UserForm more faithfully.
- Corrected UserForm build round-tripping so snapshot-derived width and height no longer grow on each `form build` cycle, preserving the persisted Designer dimensions from `snapshot` output.
- Updated the bundled docs, CLI contract, and agent guidance to reflect the UserForm discovery, inspection, snapshot, export, and warning workflow, including the experimental status of runtime image export.
- Strengthened PowerShell script coverage with behavior-oriented tests for the UserForm build and export helpers, replacing narrow string-presence checks where practical.

## v0.7.0

- Added `xlflow edit cell`, `edit range`, `edit rows`, and `edit columns` as minimal workbook-mutation helpers for AI-agent testing and visual tuning in a live Excel session.
- Added session-only workbook edit behavior for the new `edit` commands, including `--events keep|on|off` support for cell value and formula changes so `Worksheet_Change` flows can be exercised without generating temporary VBA.
- Commands now display explicit workbook state, including whether reading from saved file or live Excel session
- Added warnings when live session workbooks contain unsaved changes
- Extended workbook-backed JSON and human output with explicit `target` / `session` metadata across session-aware commands, plus top-level `edit` payloads for workbook mutation summaries.
- Updated the CLI contract, README files, ADR session policy note, and bundled xlflow skill guidance to cover the new edit workflow and session-state visibility.

## v0.6.0

- Added `xlflow export-image` to export worksheet ranges as PNG images for visual verification, including session-aware targeting, structured `target` / `output` metadata, and reliability fixes so hidden-workbook captures do not produce blank images or leak Excel processes.
- Added `--include-style` flag to `inspect range` and `inspect used-range` commands to display worksheet style metadata including cell fills, borders, merged cells, row heights, and column widths.
- Added Rubberduck-compatible folder-aware VBA sync so `xlflow pull` and `push` can round-trip nested source trees via `@Folder(...)`, recursive source discovery, duplicate module-name preflight, and nested `.frm`/`.frx` companion handling.
- Added `[vba]` configuration defaults for folder sync control, wired the settings through the Go/PowerShell bridge, and documented the new contract in the CLI spec, READMEs, and bundled xlflow skill.
- Fixed folder-sync path handling to stay compatible with Windows PowerShell 5.1 and hardened `pull` so it does not clear the existing exported source tree before the workbook opens successfully.
- Added `--no-update-check` and `XLFLOW_NO_UPDATE_CHECK=1` so interactive `new` and `init` can skip the GitHub Release lookup used by the scaffold welcome banner.
- Hardened GitHub Release packaging with stable `checksums.txt` SHA256 output and archive SBOM generation via GoReleaser.
- Extended the release workflow to install Syft and publish GitHub artifact attestations for release archives, checksums, and SBOM artifacts.
- Documented Windows-side release verification in both READMEs, including SHA256 checks, `gh attestation verify`, and the current non-goal of Authenticode signing.

## v0.5.0

- Added richer sample VBA projects, including the `world-news` NewsAPI example and the `stock-price` dashboard example, plus accompanying screenshots and README updates.
- Improved runtime error handling and diagnostics so CLI runs surface failures more clearly across the Go and PowerShell execution bridge.
- Refined release documentation and sample project metadata with formatting fixes and README polish, including Japanese README badge updates.

## v0.4.0

- Added `xlflow inspect` with workbook, sheet, range, used-range, and cell inspection for saved workbook snapshots.
- Added inspect-specific formatting and range limits so agents can read workbook structure and output without opening Excel.
- Updated the bundled xlflow agent skill and CLI contract docs to teach snapshot-first inspect workflows.

## v0.3.0

- Added automatic reuse of a matching live xlflow session workbook for workbook-backed commands when `--session` is omitted.
- Added structured save-state reporting so `push`, `run`, `session status`, and related commands can surface when a live session workbook differs from disk and needs `xlflow save`.
- Improved `run` with compile-first diagnostic mode, clearer direct-run restrictions, and fallback to `project.entry` when no macro argument is provided.
- Expanded the legacy runtime-debug lifecycle handling with helper injection and session-aware workbook reuse.
- Added a verbose `version` command that reports build metadata, script resolution, supported features, and executable details.
- Added update-checking and refreshed version/welcome messaging.
- Updated bundled PowerShell scripts, agent skill guidance, and JSON envelopes to match the new session-aware behavior.

## v0.2.0

- Bundled the PowerShell scripts used by xlflow for Excel session management, testing, tracing, and UI button manipulation.
- Added the initial session-aware command surface for opening, reusing, saving, and stopping Excel workbooks.
- Added run, pull, push, test, and UI button workflows built on the bundled PowerShell bridge.
