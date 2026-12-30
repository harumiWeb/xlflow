# xlflow CLI Contract

## Dependency-free new scaffold

`new [workbook] --plain` is an opt-in, scaffold-time option on every supported
`new` platform/backend. The ordinary default scaffold is unchanged. Plain creates
`Main.Run` using only standard VBA (`Debug.Print "Hello, world!"`) and the ordinary
document modules/directories/config/gitignore. It omits every bundled `Xlflow*`
module, dependent App/Ui samples, SampleTests and the absent XlflowAssert build
exclusion. The generated workbook must independently contain the same dependency
policy; absence in the disk tree alone is insufficient evidence.

No plain setting is persisted. Missing helpers are valid for pull/push/build/pack;
these operations never install them solely because they are absent. Explicit
`module install` remains supported. Helper-dependent operations keep their normal
diagnostics; `generate test` produces an XlflowAssert-dependent example, not a
dependency-free test runtime. Agent instructions must inspect actual helper
presence before following helper examples or adding dependencies.

Native Windows uses Excel creation (xlsm/xlam/xlsb). Native Linux/macOS and local
WSL use the file backend (xlsm, supported code pages including 1252/932). Opt-in
`new --plain --wsl` forwards the flag to Windows. The option does not alter format,
code-page, collision, staged publication, source lease or session safety rules.
File generation/extraction proves structure, never VBE compilation or execution.

## Scope

Native macOS execution, capability additions, release artifacts and filesystem
safety boundaries are specified in [Cross-platform execution](cross-platform-execution.md).

This spec defines the MVP command, configuration, JSON output, and exit-code contracts for xlflow.

xlflow is a Windows-first Go CLI that treats Excel VBA projects as source-controlled code. Excel operations use the `.NET` Excel bridge on Windows. The legacy PowerShell bridge was removed in v0.16.0; `auto` and `dotnet` are the only supported bridge modes. Linux, WSL and macOS default to local file workflows; Windows delegation requires explicit `--wsl` or `XLFLOW_WSL=1`. Source-only commands such as `lint` remain local and testable without Excel installed.

## Commands

```text
xlflow [--json] [--bridge <auto|dotnet>] new [workbook] [--with-skill] [--agent <provider>] [--no-update-check]
xlflow [--json] [--bridge <auto|dotnet>] init <workbook> [--userform-code-source frm|sidecar] [--with-module] [--with-skill] [--agent <provider>] [--no-update-check]
xlflow [--json] capabilities
xlflow [--json] docs list
xlflow [--json] docs show <topic>
xlflow [--json] rules
xlflow [--json] [--bridge <auto|dotnet>] doctor [--workbook]
xlflow [--json] [--bridge <auto|dotnet>] attach --active
xlflow [--json] backup list
xlflow [--json] backup prune [--keep-last <n>] [--older-than <duration>] [--max-total-size <size>] [--dry-run] [--all-workbooks] [--include-invalid] [--include-legacy]
xlflow [--json] backup delete --backup <backup-id>
xlflow [--json] list forms [--session]
xlflow [--json] inspect form <name> [--runtime|--designer|--both] [--initializer <method>] [--session] [--format text|json|markdown]
xlflow [--json] form new <name>
xlflow [--json] form snapshot <name> --out <path.json|path.yaml|path.yml> [--session]
xlflow [--json] form build <spec.json|spec.yaml|spec.yml> [--overwrite] [--session] [--no-save]
xlflow [--json] form export-image <name> --out <path.png> [--initializer <method>] [--overwrite] [--session]
xlflow [--json] pull [--backend auto|excel|file] [--session] [--formulas]
xlflow [--json] push [--backend excel|file] [--backup always|never] [--fast] [--changed-only] [--preserve-designer] [--session] [--no-save]
xlflow [--json] build [--base <workbook>] [--out <workbook>] [--dry-run]
xlflow [--json] rollback (--latest | --backup <backup-id>)
xlflow [--json] session start
xlflow [--json] session attach
xlflow [--json] session status
xlflow [--json] session stop [--discard]
xlflow [--json] save [--session]
xlflow [--json] recovery clear [--force]
xlflow [--json] runner install
xlflow [--json] runner remove
xlflow [--json] runner status
xlflow [--json] run [macro] [--input <workbook>] [--arg <type:value>]... [--msgbox <dialog-id=result>]... [--inputbox <dialog-id=value>]... [--filedialog <kind>:<dialog-id>=<value>]... [--ui-stream] [--save | --save-as <path>] [--headless | --interactive] [--direct] [--fast] [--diagnostic] [--session] [--timeout <duration>]
xlflow [--json] export-image [workbook] --sheet <name> --range <A1:B2> [--out <path> | --output-dir <dir>] [--name <filename>] [--format png] [--overwrite] [--session]
xlflow [--json] edit cell [workbook] --sheet <name> --cell <A1> (--value <text> | --formula <formula> | --fill <#RGB|#RRGGBB>) --session [--events keep|on|off]
xlflow [--json] edit range [workbook] --sheet <name> --range <A1:B2> (--fill <#RGB|#RRGGBB> | --clear contents|formats|all) --session
xlflow [--json] edit formula [workbook] --sheet <name> --range <A1:B2> (--formula <formula> | --formula-r1c1 <formula>) --session [--events keep|on|off] [--calculate]
xlflow [--json] edit rows [workbook] --sheet <name> --rows <1:31> --height <points> --session
xlflow [--json] edit columns [workbook] --sheet <name> --columns <A:AE> --width <chars> --session
xlflow [--json] edit sheet add [workbook] --name <name> --session [--if-missing] [--before <sheet> | --after <sheet>]
xlflow [--json] macros [--session]
xlflow [--json] ui button add --sheet <name> --cell <A1> --text <caption> --macro <module.proc> [--id <id>] [--width <points>] [--height <points>] [--create-sheet] [--verify-macro] [--session]
xlflow [--json] ui button list [--sheet <name>] [--session]
xlflow [--json] ui button remove --id <id> [--sheet <name>] [--session]
xlflow [--json] test [--filter <name>] [--module <name>] [--tag <tag>] [--isolation none|module|test] [--fail-fast] [--max-failures <n>] [--rerun-failed <n>] [--no-save] [--msgbox <dialog-id=result>]... [--inputbox <dialog-id=value>]... [--filedialog <kind>:<dialog-id>=<value>]... [--ui-stream] [--session]
xlflow [--json] diff <before-workbook> <after-workbook> [--vba-before <dir>] [--vba-after <dir>]
xlflow [--json] inspect workbook [--session] [--format text|json|markdown]
xlflow [--json] inspect sheets [--session] [--format text|json|markdown]
xlflow [--json] inspect range [<sheet!A1:B2>] [--sheet <name> --address <A1:B2>] [--max-rows <n>] [--max-cols <n>] [--include-style] [--session] [--format text|json|markdown]
xlflow [--json] inspect used-range [<sheet>] [--sheet <name>] [--max-rows <n>] [--max-cols <n>] [--include-style] [--session] [--format text|json|markdown]
xlflow [--json] inspect cell [<sheet!A1>] [--sheet <name> --address <A1>] [--session] [--format text|json|markdown]
xlflow [--json] inspect calls [--path <dir-or-file>] [--from <module-or-procedure>] [--to <name>] [--include-members] [--include-builtins] [--format text|json|markdown]
xlflow [--json] inspect symbols [--path <dir-or-file>] [--include-private] [--include-labels] [--module <name>] [--format text|json|markdown]
xlflow inspect form-positive --manifest <project-relative.json> --query hover|completion --position <line:character> [--format json]
xlflow [--json] impact <Module.Procedure> [--path <dir-or-file>] [--direction callers|callees|both] [--depth <n>]
xlflow [--json] graph dependencies [--path <dir-or-file>] [--module <name>]
xlflow [--json] inspect-gui
xlflow [--json] lint
xlflow [--json] fix <path> [<path>...] --rule VB044|VB080|VB084|VB086 [--apply]
xlflow lsp (--stdio | --check | --version) [--log-file <path>] [--performance-log]
xlflow [--json] fmt [--write|--check|--diff] [--line-numbers <preserve|add|remove|renumber>] [--stdin] [<path>...]
xlflow [--json] encoding check [<path>...]
xlflow [--json] encoding convert --from cp932 [<path>...]
xlflow [--json] analyze [--performance-log]
xlflow [--json] metrics
xlflow [--json] check
xlflow [--json] generate test <module-name>
xlflow [--json] module new <name> --type standard|class
xlflow [--json] module remove <module-name>
xlflow [--json] module rename <old-name> <new-name>
xlflow [--json] module install [--push]
xlflow [--json] process list
xlflow [--json] process cleanup <pid>
xlflow [--json] process cleanup --auto
xlflow [--json] process cleanup --all [--yes]
xlflow [--json] skill install [--agent <provider> | --target <dir>] [--force]
xlflow [--json] version [--verbose]
xlflow [--json] update check
```

`--json` is a persistent global flag and can be used with every command, including `new` and `init`. With `--json`, stdout must contain exactly one complete JSON document for the final command result. Progress, human-readable logs, UI/debug streams, and warnings that are not part of the final JSON payload must go to stderr so editor integrations and agents can safely parse stdout with a single JSON decoder.

`docs list` and `docs show` read the executable's embedded guides without
project configuration, Excel, or network access. Text output from `docs show`
is the raw Markdown. In JSON mode, `docs list` sets `docs.topics` to an ordered
array of `{topic, description}`, and `docs show` sets `docs` to
`{topic, description, markdown}`. Topic names are exact. An unknown topic
uses exit code 2 and `error.code = "docs_topic_unknown"`.

Unknown top-level commands fail loudly before any workbook or project configuration is loaded. In text mode, `xlflow <unknown-command>` writes an error to stderr, includes close command suggestions when Cobra finds them, points to `xlflow --help`, and exits with code `2`. With `xlflow --json <unknown-command>`, stdout contains a structured failure envelope with `error.code = "unknown_command"` and optional `error.suggestions`.

Flag parsing and positional argument errors exit with code `2`. Text output
reports the problem and the command's help invocation on stderr. In JSON mode,
stdout carries one failure envelope with `error.code = "cli_args_invalid"`
and the help invocation in `error.suggestions`. Command-specific errors
retain their own codes.

Linux defaults do not depend on WSL detection. All Linux environments, including WSL-derived containers and marker-free kernels without interop, select local file workflows. WSL identity is detected separately from interop availability. No Windows executable search, interop process, or path conversion occurs for normal local file paths.

Global `--wsl` opts eligible workbook commands into Windows execution, before backend selection. `XLFLOW_WSL=1` enables the same request; `0` or unset disables it. CLI Boolean values override the environment, including `--wsl=false`; Cobra Boolean parsing is used (`--wsl false` is not a separated Boolean assignment). Other environment values return `wsl_args_invalid` (exit 2) unless overridden. Native Windows behavior is unchanged without opt-in; explicit opt-in on native Windows or ordinary Linux returns `wsl_environment_unsupported` (exit 3).

With opt-in, the existing workbook-command classification delegates even explicit file backends and pure-Go workbook commands such as pack; source-only commands and help/completion stay local. Delegated `push` uses the Windows Excel default unless `--backend` is explicit. `push --wsl --backend file` uses the Windows file backend. `--backend excel` alone never delegates and fails clearly on Linux. Consume delegation flags without disturbing values or arguments after `--`, disable `XLFLOW_WSL` in the child through `WSLENV`, and retain the internal recursion marker. Explicit failures never fall back. Preserve process streams, arguments, cancellation and child exit codes.

Local file safety retains lock files and saved session records. Foreign Windows session paths conservatively block Linux/macOS file mutation without any Windows probe. Local `doctor` and `capabilities` expose additive `diagnostics.host` and `diagnostics.execution` fields (`target`, `backend`, `wsl_requested`, `interop_probed`, nullable `interop_available`, nullable `unavailable_reason`). Unprobed interop is null, not false, and does not fail local doctor. Delegated doctor preserves its Windows diagnostics. No unsolicited warning is emitted merely for local Linux/WSL use.

Migration: `xlflow push --wsl`, `xlflow run Main.Run --wsl`, `export XLFLOW_WSL=1`, and `xlflow push --wsl=false`.

Delegated projects must be located under a Windows-mounted drive such as `/mnt/c/...`. The WSL working directory and absolute workbook, source/spec, input, save, and output path arguments are translated with `wslpath -w`; relative paths remain relative to the shared project directory. WSL-only absolute paths such as `/home/user/project` fail before Windows starts. Windows xlflow resolution uses `XLFLOW_WINDOWS_EXE` first and then `xlflow.exe` from the interoperable PATH. The override accepts either a Windows absolute path or a WSL path to an `.exe`.

The delegated process extends `WSLENV` with xlflow-owned runtime variables, including `XLFLOW_EXCEL_BRIDGE`, `XLFLOW_MODE`, and `XLFLOW_NO_UPDATE_CHECK`, so their WSL values reach Windows. Projects that require additional custom environment variables inside VBA must add those names to `WSLENV` themselves.

When `--json` is not set, output is optimized for humans rather than machines. Interactive terminals may use Bubble Tea/Lipgloss presentation, color, and progress spinners for Excel COM-backed commands. Non-interactive output, such as CI logs and pipes, stays static and text-oriented while preserving the same command result information. Machine consumers must use `--json` instead of parsing human output.

Excel COM-backed commands report progress on stderr. Interactive stderr terminals may show Bubble Tea/Lipgloss spinner output, while `--json` or non-interactive runs fall back to line-oriented stderr progress so stdout remains a single final human result or JSON envelope. Commands that stream UI or debug events to stderr may suppress separate progress output. Agents should wait for process exit instead of parsing interim stderr progress text.

`run --ui-stream` and `test --ui-stream` add a second stderr-only channel for headless `XlflowUI` activity. When enabled, xlflow streams resolved `XlflowUI.MsgBox`, `XlflowUI.InputBox`, and `XlflowUI` file dialog wrapper events to stderr in real time as lines such as `xlflow: ui kind=msgbox id=confirm-save source=default result=yes` or `xlflow: ui kind=file-open id=input-files source=scripted value=C:\temp\a.txt | C:\temp\b.txt`. This stream never writes to stdout, so `--json` stdout remains valid. When `--ui-stream` is enabled, final command results also include the structured `ui.events` payload. InputBox values are redacted by default in both the streamed stderr lines and the final event payload.

`run` and `test` also enable terminal streaming for explicit `XlflowDebug.Log(...)` calls by default. New scaffolded projects include `src/modules/Xlflow/XlflowDebug.bas`, which mirrors its message to the normal VBA Immediate Window and, during xlflow execution, also writes realtime stderr lines such as `xlflow: debug source=XlflowDebug.Log mode=headless message=starting run` without requiring an extra CLI flag. This stream never writes to stdout, so `--json` stdout remains valid. Final command results may include top-level `debug.events`, plus `debug.count` and `debug.truncated` when xlflow retained only the most recent debug lines.

Excel COM-backed commands also include top-level `bridge` metadata identifying the xlflow Excel bridge process. The .NET bridge returns `name`, `version`, `protocol_version`, `runtime`, `architecture`, and may also include `commit`. If workbook VBA launches its own external PowerShell process, that workbook-side host is workbook behavior and is not an xlflow bridge provider.

`doctor --json` adds a top-level `diagnostics` object. `bridge` metadata and `diagnostics` serve different purposes: `bridge` identifies the bridge process itself, while `diagnostics` describes the probed Excel/runtime environment. `diagnostics.requested_bridge` records the requested mode, `diagnostics.selected_bridge` records the resolved provider, `diagnostics.fallback=false`, and `diagnostics.legacy=false`. Successful output also includes `diagnostics.protocol_version`, nested `runtime`, and nested `excel` probe fields. `diagnostics.excel.vbide_access` reports runtime VBE availability, `diagnostics.excel.vbproject_access` reports whether xlflow can access a temporary workbook's `VBProject.VBComponents`, and `diagnostics.excel.trust_vba_access` reports the best-effort registry state for Excel Trust Center `AccessVBOM` as `true`, `false`, or `null` when it cannot be determined. If any of those access fields is explicitly `false`, xlflow adds warning `vba_object_model_access_disabled` and hint `enable_vba_object_model_access`; the same guidance is also attached to setup failures such as `new` bootstrap `push` or `init` bootstrap `pull` failures that report denied VBProject/VBIDE access. Default `doctor` does not open the configured workbook; `doctor --workbook` opens and closes it, reports `diagnostics.workbook_openable`, and when the workbook opens reports `diagnostics.workbook_vbproject_access` for that configured workbook. If `xlflow.toml` is absent, `doctor` remains successful for project-independent diagnostics, sets `diagnostics.project_config.found=false`, skips source/workbook-dependent checks, and emits `warnings`/`hints` for creating or initializing a project; `doctor --workbook` in that state is also skipped rather than failed because no configured workbook exists. `doctor` also reports generated TypeLib database status in top-level `type_db`; when the generated DB has not been initialized or is stale, the command remains successful but adds `warnings` and `hints` suggesting `xlflow type db init` or `xlflow type db refresh --library all`. Under WSL, the delegated Windows result is preserved and augmented with `diagnostics.host`, `diagnostics.windows`, and `diagnostics.path_translation`. These report WSL/distro detection, Windows xlflow path/version, bridge and Excel availability, and the translated project working directory. A WSL/Windows xlflow version mismatch is a warning rather than a hard failure.

`new` creates a fresh macro-enabled workbook, Excel add-in, or Excel binary workbook under `build/`, scaffolds the same project layout as `init`, and then automatically `push`es the scaffolded VBA source into that workbook so the initial workbook and `src/` tree start in sync. Without an argument it creates `build/Book.xlsm`; when the argument has no extension, `.xlsm` is appended. Explicit `.xlsm`, `.xlam`, and `.xlsb` filenames are accepted; any other extension is rejected with a validation error. `.xlsm` creation uses Excel file format `52` (`xlOpenXMLWorkbookMacroEnabled`), `.xlam` creation uses file format `55` (`xlOpenXMLAddIn`), and `.xlsb` creation uses file format `50` (`xlExcel12`). Creating an `.xlam` project only writes the add-in file under `build/`; it does not call `Application.AddIns.Add`, mark the add-in installed, copy it into an Office add-ins directory, or otherwise modify persistent Excel add-in configuration. New projects write `[userform].code_source = "sidecar"` into `xlflow.toml` and seed `[pack.blank].code_page` from the new workbook VBA project. `init` seeds the same setting from the copied workbook project; managed source files remain UTF-8.

The bundled source generated by `new` is expected to produce no findings with the default `xlflow analyze` configuration. This contract covers xlflow-owned scaffold modules; it does not suppress findings in user-authored VBA.

On Windows and through WSL delegation, `init` accepts an existing `.xlsm`, `.xlam`, or `.xlsb` path, copies that workbook into the new project's `build/<basename>` path without changing the filename, extension, or workbook format, records that project-local `build/...` path in `xlflow.toml` under `[excel].path` (for example `build/Sales.xlsm`, `build/SalesAddin.xlam`, or `build/LargeModel.xlsb`), and then automatically `pull`s VBA from the copied workbook into `src/` so the initial source tree reflects workbook reality without a second command. Initialized projects write `[userform].code_source = "sidecar"` by default; this imports canonical Designer specs and code sidecars. Pass `init --userform-code-source frm` explicitly when `.frm` artifacts must remain the code authority, including custom-control artifact workflows; after the bootstrap pull, xlflow generates `src/forms/specs/<FormName>.yaml` for each imported UserForm using the same non-executing Designer inspection basis as `form snapshot`, while sidecar code is produced by the normal sidecar-aware pull path under `src/forms/code/<FormName>.bas`. Accepted `--userform-code-source` values are `frm` and `sidecar`, with `sidecar` as the default; any other value fails with `init_failed`. Because this bootstrap pull and sidecar spec generation open Excel/VBIDE, `init` uses Excel COM on these paths and returns an environment failure if the automatic import cannot complete. `init --with-module` additionally installs `XlflowAssert.bas`, `XlflowRuntime.bas`, `XlflowUI.bas`, and `XlflowDebug.bas` into the configured module source root after the bootstrap pull, then automatically `push`es those helper modules into the copied workbook so source and workbook finish in sync. `init --with-module` refuses to overwrite existing helper source files. The analyzer-clean contract for this option applies to the newly installed xlflow helper modules; imported user VBA remains subject to its own findings.

On Linux (including WSL) and macOS, `new` creates a project and workbook from scratch and `init` reads supported saved `.xlsm` files directly. See their portable file contracts in [JSON Envelope](#json-envelope).

`new` and `init` create or update a project-local `.gitignore`. The managed entries ignore Excel temporary files (`~$*.xls*`, `*.tmp`), Excel add-ins (`*.xlam`), and xlflow-generated state (`.xlflow/`, `build/`). Existing `.gitignore` content is preserved; missing managed entries are appended without duplicating entries that are already present.

`module new <name> --type standard|class` is a source-only scaffold command. It requires an initialized project, validates `<name>` as a bare VBA component name without path separators or extensions, and refuses to overwrite existing files. `--type standard` writes `[src].modules/<Name>.bas` with `Attribute VB_Name = "<Name>"` and `Option Explicit`. `--type class` writes `[src].classes/<Name>.cls` with the minimal exported class header, `Attribute VB_Name = "<Name>"`, and `Option Explicit`. `--type` is required; missing or unsupported values fail with `module_new_args_invalid`, and filesystem/configuration failures use `module_new_failed`. Successful JSON uses `command="module new"` and `source.created[]`, `source.kind`, `source.name`, and `source.path`.

`module remove <module-name>` is a source-only mutation command. It resolves source modules case-insensitively by basename across configured standard-module, class, form, and workbook document-module roots. Standard modules remove the matching `.bas`; class modules remove the matching `.cls`; UserForms remove the matching `.frm` plus any same-name `.frx`, `src/forms/code/<Name>.bas`, and `src/forms/specs/<Name>.yaml|yml|json` artifacts. Document modules under `[src].workbook` are protected and fail with `protected_module`. Missing, ambiguous, invalid, duplicate, or unsafe targets fail explicitly and return a non-zero status. Successful text output states that `xlflow push` is required to apply the source deletion to the workbook. Successful JSON uses `command="module remove"` and `source.operation="module.remove"`, `source.module`, `source.kind`, `source.removed[]`, and `source.requires_push=true`.

`module rename <old-name> <new-name>` is a source-only mutation command. It validates `<new-name>` as a bare VBA component name, rejects collisions across all configured source roots, refuses document modules under `[src].workbook`, renames the source file, and updates `Attribute VB_Name` where present. UserForm renames also update the top-level `.frm` `Begin ... <Name>` declaration and move same-name `.frx`, sidecar code, and persisted spec artifacts; for specs, `form.name` is updated while other spec fields such as captions and controls are preserved. Successful text output states that `xlflow push` is required to apply the source rename to the workbook. Successful JSON uses `command="module rename"` and `source.operation="module.rename"`, `source.old_name`, `source.new_name`, `source.kind`, `source.renamed[]`, and `source.requires_push=true`.

`module install` installs the bundled helper modules `XlflowAssert.bas`, `XlflowRuntime.bas`, `XlflowUI.bas`, and `XlflowDebug.bas` under the configured `[src].modules/Xlflow/` directory of an existing xlflow project without changing the workbook by default. `module install --push` additionally imports those helper modules into the configured workbook through the normal `push` path. The command refuses to overwrite target files and also refuses a legacy root-level helper collision, so it never creates two source files for the same VBA component.

`generate test <module-name>` creates a new test module file under the configured `[src].modules` directory. The generated file includes the standard module header, `Option Explicit`, lifecycle hook stubs (`BeforeAll`, `AfterAll`, `BeforeEach`, `AfterEach`), and a sample test sub. The command fails if a file with the same name already exists. The module name must not include the `.bas` extension.

`new` and `init` do not create `prompts/agent.md`. Use `--with-skill` to install the bundled `xlflow` AI agent skill during project creation. `--agent` selects one of `agents`, `codex`, `claude`, `cursor`, or `gemini`. When `--with-skill` is used without `--agent` in an interactive terminal, xlflow opens a Bubble Tea provider selector. With `--json` or non-interactive input, `--agent` is required.

Interactive `new` and `init` runs may show a welcome banner that checks the latest GitHub Release via the GitHub Releases API. `--no-update-check` disables that network request for the current invocation. Setting `XLFLOW_NO_UPDATE_CHECK=1` also disables it. JSON and non-interactive runs do not render the welcome banner and do not perform this update check.

After successful `new` and `init` project setup, xlflow attempts best-effort reconciliation of the global generated TypeLib database against the supported catalog when the manifest is missing or stale. The automatic bootstrap uses `all` and skips unavailable known libraries. It never changes the command exit code: project creation remains successful if TypeLib import is unavailable, Excel/Office is not installed, or the command is running in an environment that cannot use the Windows bridge. Successful results add `Type database: ...` log lines and may include top-level `type_db`. Failed bootstrap attempts add `warnings` and `hints` that direct users to `xlflow type db init`.

`skill install` installs the bundled `xlflow` skill without creating or changing an xlflow project scaffold. Provider targets are:

- `agents`: `.agents/skills/xlflow`
- `codex`: `.codex/skills/xlflow`
- `claude`: `.claude/skills/xlflow`
- `cursor`: `.cursor/skills/xlflow`
- `gemini`: `.gemini/skills/xlflow`

For GitHub Copilot, use `agents` because Copilot reads repository instructions from `.agents`. `--target <dir>` installs to `<dir>/xlflow` instead of a provider default. `--agent` and `--target` cannot be combined. Existing skill directories are not overwritten unless `--force` is set. If neither `--agent` nor `--target` is provided, interactive terminals use the Bubble Tea provider selector; `--json` and non-interactive runs return a configuration error instead.

`version` reports build metadata. A root `--version` invocation exits with code
`2` and points to `xlflow version`. `version --verbose` additionally includes the resolved executable path, Go/build information when available, embedded-versus-override PowerShell script resolution details, and a supported-feature list. This command does not require Excel COM.

`update check` queries the latest GitHub Release and compares it with the current xlflow build version. The command does not require Excel COM. Successful JSON uses `command="update check"` and includes top-level `update.current_version`, `update.latest_version` when a newer release is available, `update.update_available`, and optional `update.release_url`. Versions that cannot be parsed as semantic versions, such as `dev`, are treated as not updateable and return `update_available=false`. Network, API, or malformed release responses fail with `error.code="update_check_failed"` and exit code `3`.

`lsp --stdio` starts the reusable VBA language server over Language Server Protocol JSON-RPC using standard input and standard output. While the server is running, stdout is reserved exclusively for framed LSP messages; normal logging goes to stderr by default or to `--log-file <path>` when supplied. `--performance-log` is opt-in and writes one structured log line per measured operation to the same logging destination. Performance records include the operation, document URI or path where applicable, document version or generation, input bytes and lines, elapsed time, result count, and outcome; diagnostics records also report whether an obsolete result was discarded, and cache-aware operations may report a cache hit or miss. `textDocument/didOpen` records the synchronous handler duration separately from background analysis. Full diagnostics uses the same enabled-rule capability graph as batch analysis. Concurrent Full requests for one project revision share immutable capability results; a new revision or a change between incomplete and complete project evidence invalidates the previous values. Capability build counters such as `capability_typedb_builds`, `capability_resolution_builds`, `capability_effects_builds`, `capability_array_builds`, `capability_object_builds`, `capability_dataflow_builds`, `capability_dictionary_builds`, `capability_application_state_builds`, `capability_event_reentry_builds`, `capability_public_api_type_index_builds`, and `capability_excel_loop_symbols_builds` are stderr/developer telemetry only and never appear in LSP diagnostic payloads. Workspace-overlay records use `operation="workspaceSymbols/overlay"` and include the overlay generation, elapsed time, outcome, and whether an obsolete result was discarded. `textDocument/didChange/parse` records additionally contain `parse_mode` (`incremental`, `deferred_full`, `full_fallback`, or `retained`) and a `fallback_reason` when applicable. The initial declaration index record uses `operation="workspaceDeclarations/index/initial"`; the semantic workspace index retains `operation="workspaceSymbols/index/initial"`. Both include `file_count`, elapsed time, outcome, and the complete stderr-only counter snapshot. Startup/project-preparation profiling adds stable `stage` records for `workspaceDiscovery`, per-file `declarationIndexing` and `semanticIndexing`, `projectSnapshot`, resolver/view/materialization, effect and constant preparation, `projectChange`, dependency fingerprint updates, and scheduler `permitWait`. Stage and counter records never become LSP response fields; see [`docs/specs/lsp-performance-profiling.md`](./lsp-performance-profiling.md) for the benchmark and pprof procedure. The initial MVP supports `initialize`, `initialized`, `shutdown`, `exit`, `textDocument/didOpen`, incremental `textDocument/didChange`, `textDocument/didClose`, `workspace/didChangeWatchedFiles`, diagnostic publication, `textDocument/documentSymbol`, `workspace/symbol`, `textDocument/definition`, `textDocument/references`, `textDocument/prepareRename`, `textDocument/rename`, `textDocument/hover`, `textDocument/completion`, `textDocument/signatureHelp`, `textDocument/formatting`, `textDocument/semanticTokens/full`, `textDocument/semanticTokens/full/delta`, `textDocument/codeAction`, and `textDocument/codeLens`. The server accepts ordered UTF-16 ranged changes and retains whole-document replacements as a compatibility fallback. Ranged changes build tree-sitter edit coordinates from raw UTF-8 source and parse against an edited clone of the previous snapshot tree; the prior snapshot remains readable until its retirement completes. Unreconcilable coordinates and invalid version ordering retain the last valid snapshot until a full replacement resynchronizes the document. Open editor buffers are authoritative over filesystem content until `didClose`.

TypeDB is loaded once during LSP server construction, outside the revision-scoped diagnostics recorder; `capability_typedb_builds` is therefore not emitted by LSP performance telemetry.

LSP analysis execution is bounded and classed as interactive, Fast, or
background. Interactive hover, definition, completion, signature help,
document-symbol, and CodeLens work has admission priority over Fast diagnostics
and background Full diagnostics, semantic indexing, deferred project work, and
semantic-token cache misses. Background work leaves practical capacity for
interactive requests and releases it cooperatively when a document generation
is superseded. Performance records expose `analysis_permit_wait_ms`,
`interactive_wait_ms`, `background_wait_ms`, `current_workers`, and
`max_active_workers`; scheduling does not alter diagnostic contents, symbol
results, generation ordering, or publication determinism.

Revision-scoped semantic query reuse in Full diagnostics follows the
process-local ownership, key, invalidation, and cancellation contract in
`docs/specs/vba-semantic-query-dag.md`. Its hit, miss, invalidation, and kernel
recomputation counters remain stderr-only developer telemetry and never become
LSP diagnostic fields.

`didOpen` synchronously registers the snapshot and reserves its analysis generation, but does not wait for derived work. Small or non-VBA documents retain their existing Full-diagnostics path. A VBA document with at least 10,000 source lines publishes a bounded procedure-local Fast preview immediately; after that publication it starts the workspace overlay, while the Full diagnostics pass is released by the existing open-delay timer. The workspace declaration index is prepared independently from semantic IR/CFG indexing, so workspace symbol, hover, definition, completion, and signature-help queries may use complete declarations while semantic readiness is still pending. `didChange` publishes the incremental snapshot, schedules procedure-scoped Fast diagnostics after a 300 ms debounce, builds the matching overlay after Fast publication, and schedules Full diagnostics after two seconds of editor idle; each open document has at most one active worker. A Full publication completely replaces Fast and a lower phase cannot overwrite a higher phase for the same generation. Fast results recalculate changed procedures, rebase safe unchanged procedure diagnostics, reapply current suppressions, and omit stale interprocedural findings until Full validation. Overlay and diagnostics results are therefore eventually published rather than being available before the lifecycle handler returns. While the newest overlay is pending, workspace-wide symbol and Call Hierarchy queries mask that document's saved and previously published entries, so they may be temporarily incomplete but never return stale information for the open buffer. Diagnostic call resolution constructs one immutable indexed workspace view and merges current open-document declarations once per request. Document-local completion, hover, and signature help read the current snapshot directly and do not wait for overlay analysis. Only work whose generation, lifecycle, snapshot, and publication phase still match the newest open document may publish. Superseding edits, `didClose`, reopen, and shutdown cancel obsolete work; internal analysis loops observe cancellation, publish no partial diagnostics, and do not retain canceled IR or control-flow builds as completed cache entries. Different documents may be analyzed concurrently. `didClose` invalidates the generation, stops both timers, drops lifecycle-local diagnostic/artifact reuse, restores the saved workspace entry, and publishes an empty diagnostic result that cannot be followed by results from an older lifecycle. Diagnostics use `source="xlflow"` and xlflow rule IDs such as `VB001`, `VB005`, `VB014`, and `VB020`. LSP diagnostics reuse the file-local lint rules used by `xlflow lint` against the current in-memory buffer; CLI `lint` and `analyze` always run Full analysis, and project-wide/filesystem-only lint checks such as unused private procedure detection remain CLI-only.

Source completion uses declaration-index prefix queries for standard module qualifiers in statement, Call, value and As contexts, with current open buffers taking precedence. Module and Enum member candidates respect accessibility and value/type/call binding; module-qualified UDTs are offered in As positions, while module-qualified Enum types are withheld. See [source completion](./source-completion.md) for the context matrix, shadowing, protocol kinds and Modules-tree declaration navigation contract.

The VBA LSP recognizes xlflow documentation comments written as consecutive `'''` lines directly before a declaration, with optional blank lines and Rubberduck annotation lines between the comment block and the declaration. The first paragraph is the summary; `Args:` entries of the form `name: description` are matched to procedure parameters; `Returns:` describes function and `Property Get` results; `Errors:`, `Remarks:`, `Examples:`, `See Also:`, `Deprecated:`, and unknown sections are preserved as markdown body content. Rubberduck `@ModuleDescription`, `@Description`, and `@VariableDescription` annotations are accepted as fallback descriptions, with `'''` documentation taking precedence. Hover, Signature Help, and Completion documentation use the same parsed model. Completion is triggered by `.`, `"`, `'`, and `@`; when a line contains only `'''` immediately before a supported procedure declaration, completion offers a `Generate documentation comment for <name>` snippet, and when `@` is typed inside an apostrophe comment, completion offers Rubberduck description annotation snippets. Code actions offer the same documentation comment generation for supported declarations without existing documentation.

The LSP recognizes direct `.yaml`, `.yml`, and `.json` files in the configured `src.forms/specs` directory (default `src/forms/specs`) as UserForm specification candidates. Path-based recognition deliberately includes malformed and wrong-`kind` specifications so the editor can report `UFY001` YAML syntax failures and the shared `UFV001`–`UFV016` UserForm contract diagnostics, including unknown/missing fields, type and fixed-value errors, unsupported controls or properties, parent/reference errors, ProgID mismatches, support-level warnings, and snapshot-only unresolved-control placeholders. YAML diagnostics map unknown and unsupported fields to keys, invalid values and references to scalar values, and fieldless structural failures to the nearest affected mapping or collection. Structured-data files outside that directory are ignored. JSON is detected and reserved for the same future feature path but currently returns no editor features.

LSP rename is intentionally conservative and identity-based. `textDocument/prepareRename` returns a range only for high-confidence project/source symbols: local variables, parameters, procedure-local constants, private or implicit-private module variables/constants, same-module private procedures, and same-procedure labels referenced by `GoTo`, `GoSub`, `Resume`, or `On Error GoTo`. `textDocument/rename` returns edits only for resolved references to that same declaration and never edits strings or comments. Rename is rejected for host, Office, TypeLib, external library, public project-wide API, module/class file, `Attribute VB_Name`, UserForm control, event-handler, property group, ambiguous, or unresolved targets.

The LSP advertises `codeLensProvider` with `resolveProvider=false`. `textDocument/codeLens` returns command-bearing CodeLens entries for runnable no-argument VBA `Sub` procedures from the current in-memory document. Normal procedures use `xlflow.runProcedure`; test procedures whose names match `Test*`, `test*`, or `*_Test` use `xlflow.runTestProcedure`. UserForm event-style procedures are hidden by default and can be enabled through initialization options supplied by the editor client.

For UserForm modules, the LSP reads tracked `.frm` text without opening Excel and extracts design-time controls declared by `Begin MSForms.<Control> <name>` blocks. Those controls participate in document symbols, definition lookup, hover, and completion for code such as `Me.txtName.Text` and `Me.Controls("txtName").Text`. In sidecar mode, code-behind files under `src/forms/code` resolve controls from the sibling `src/forms/<FormName>.frm` artifact.

`lsp --check` performs server preflight without starting JSON-RPC transport. Before `lsp --check` and `lsp --stdio` load the type database, xlflow attempts best-effort generated TypeLib DB initialization when the global generated DB is missing or stale; failures are reported as warnings/logs and do not prevent the LSP from using only the embedded built-in database. It loads the built-in VBA/COM type database plus any valid global generated TypeLib DB and validates that parser initialization succeeds. Missing generated DB files are not failures; malformed generated JSON is ignored with a server log warning and the built-in database remains authoritative. If `xlflow.toml` is absent, `lsp --check` uses the default configuration because the preflight does not need a workbook project. `lsp --version` prints LSP server build metadata. Exactly one of `--stdio`, `--check`, or `--version` is required. The stdio LSP server advertises full-document semantic tokens plus `textDocument/semanticTokens/full/delta` for VBA syntax, declarations, built-in database symbols, member expressions, and UserForm controls. Each cached full result has an opaque `resultId`; the server retains the four most recent results for each open document and returns a full result when the requested ID is unknown, expired, from another document lifecycle, or not delta-efficient. Range semantic token requests remain unsupported.

`type db status`, `type db init`, `type db refresh`, and `type db clean` manage the global generated TypeLib database under `~/.xlflow/typelib` by default. `XLFLOW_TYPE_DB_DIR` or the command-local `--dir` flag can override the directory for testing or advanced workflows. `status` is read-only and reports manifest presence, schema version, informational generator version, TypeDB catalog revision, generated files, library LIBID/version metadata, stale state, and LSP search order. `init` generates the database only when the manifest is missing or stale; `refresh` always regenerates the database, effectively replacing `clean` followed by `init` with one command; `clean` deletes the generated DB directory. `refresh --force` remains accepted as a compatibility no-op because refresh already overwrites the generated database. The default manual importer target is Excel (`--library excel`). `--library` may be repeated, comma-separated, or set to `all` to import every known library present on the machine. The known catalog includes Excel, Office, MSForms, Scripting, ADODB, VBIDE, Outlook, DAO/ACE DAO, MSXML, WinHTTP, Word, PowerPoint, Access, Windows Script Host, WMI Scripting, and VBScript RegExp. DAO prefers ACE DAO and falls back to DAO 3.6. `all` skips unavailable known libraries and fails only when none can be generated; it never means every TypeLib registered under `HKCR\\TypeLib`. Automatic project and LSP bootstrap uses `all`, while explicit manual selection remains unchanged. The generated JSON uses the same `internal/vbadb` schema as embedded databases, marks generated entries with `confidence="generated"` and `source="typelib"`, and may include TypeLib/registry-derived `progids` mappings for LSP `CreateObject("...")` late-binding inference. Registry TypeLib versions are parsed using COM hexadecimal major/minor semantics, and referenced user-defined types retain the qualifier of their actual containing TypeLib.

`list forms` opens the configured workbook through the same session-aware Excel bridge as other workbook-backed read commands and lists `VBProject.VBComponents` entries whose type is `3` (`vbext_ct_MSForm`). Each returned form includes `name`, `component_type="MSForm"`, `has_frx`, `source_path`, and optional `frx_path`. The source paths are project-relative expected source-tree locations resolved with the same folder-aware path logic as `pull`, not proof that a `.frm` export already exists. `list forms` does not load UserForms at runtime and therefore does not execute `UserForm_Initialize`. When VBProject access is blocked, the command returns `vbproject_access_denied` with guidance to enable Trust Center access.

`inspect form` opens the configured workbook through Excel COM and returns structured UserForm state instead of file-based workbook cells. The command supports three basis modes: `runtime`, `designer`, and `both`; the default is `runtime`. Runtime inspection runs against a temporary workbook copy created from the current source workbook state, so loading the form, executing `UserForm_Initialize`, and invoking an explicit initializer do not mutate the source workbook or attached live session. Designer inspection reads `VBProject.VBComponents(name).Designer` directly from the source workbook without loading the form at runtime or requiring workbook VBA to execute. `--both` returns both snapshots in one response. `--initializer <method>` is optional and is valid only with `runtime` or `both`; when present, xlflow invokes that public form method with `ThisWorkbook` inside the temporary runtime copy after runtime load and before control enumeration. Runtime inspection always warns that it executed `UserForm_Initialize`, and it adds warnings for temporary-copy execution and explicit initializer invocation when applicable. The top-level inspect payload uses `inspect.target="form"` and `inspect.source="excel_com"`. Single-basis results use `inspect.form`; `--both` uses `inspect.forms.runtime` and `inspect.forms.designer`. Control snapshots include name/type and common UI state such as caption, text/value, geometry, enabled/visible state, selected index, and list items when the control exposes them. Missing forms fail with `form_not_found`; invalid flag combinations fail with `inspect_form_args_invalid`.

`form new <name>` is a source-only sidecar UserForm scaffold command. It requires `[userform].code_source = "sidecar"`, validates `<name>` as a bare VBA component name, creates `[src].forms/code/<Name>.bas` containing `Option Explicit`, and creates `[src].forms/specs/<Name>.yaml` containing a minimal `xlflow.userform` Designer spec with canonical `form.width: 240` and `form.height: 180` plus commented control examples. It does not create `.frm` or `.frx` artifacts because those remain generated by `form build` / `pull`. Existing code or spec files fail before any file is written. In `frm` mode it fails with `form_new_requires_sidecar`; invalid names fail with `form_new_args_invalid`; filesystem/configuration failures use `form_new_failed`. Successful JSON uses `command="form new"` and `source.created[]`, `source.kind="form"`, `source.name`, `source.code_path`, `source.spec_path`, and `source.code_source="sidecar"`.

`form migrate sidecar [FormName]` converts tracked UserForm source artifacts from `frm` code-source mode to `sidecar` mode. It loads `xlflow.toml`, enumerates `.frm` files under `[src].forms` excluding reserved `code` and `specs` directories, optionally filters to one bare form name, extracts code-behind with the UserForm `.frm` splitter, writes `src/forms/code/<FormName>.bas` without exported `Attribute VB_*` header lines, and writes `src/forms/specs/<FormName>.yaml` from non-executing Designer inspection. Because the Designer spec is captured from the configured workbook, the command fails with `form_migrate_conflict` when source files are newer than the workbook; users must `push` source-only edits or `pull` workbook state before migration. It keeps `.frm` and `.frx` artifacts in place and does not mutate `.frx`. Existing sidecar code that differs from the `.frm` code-behind, or any existing spec file, fails with `form_migrate_conflict` unless `--overwrite` is supplied; same-content sidecar code may be reported in `source.skipped[]`. The config switch to `[userform].code_source = "sidecar"` happens only after selected forms are inspected and artifacts are written. Already-sidecar projects run as an idempotent repair/completion flow and leave config unchanged. Successful JSON uses `command="form migrate sidecar"` and `source.operation="userform.migrate_sidecar"`, `source.code_source_before`, `source.code_source_after`, `source.forms[]`, `source.created[]`, `source.updated[]`, `source.skipped[]`, `source.config_path`, and `source.requires_push=false`. Bad arguments fail with `form_migrate_args_invalid`; Designer inspection/spec conversion failures fail with `form_migrate_inspect_failed`; filesystem/config update failures use `form_migrate_failed`.

`form snapshot` persists a Designer UserForm spec from the same non-executing VBIDE Designer inspection basis as `inspect form --designer`. It does not load the form at runtime, run `UserForm_Initialize`, or inject and execute a helper macro for normal snapshot capture; concrete design-time control types are resolved from `ProgId` and COM type metadata when Excel exposes them. `--out` is required; there is no `--designer` flag because snapshot is fixed to Designer mode. `.json` writes JSON; `.yaml` and `.yml` write YAML; any other extension fails with `form_snapshot_args_invalid` before Excel opens. The persisted file always uses `schemaVersion`, `kind`, `basis`, `coordinateSystem`, `form`, `controls`, and `warnings`, and converts inspect snake_case keys such as `prog_id`, `tab_index`, and `selected_index` into camelCase spec fields. Persisted `controls` are a flat array with stable `id`, optional `parentId`, and optional `zIndex`; nested control trees are reconstructed from those references instead of persisting recursive `controls` arrays as the canonical source of truth. Explicit duplicate control `id` values are validation errors rather than auto-corrected because `id` and `parentId` are the canonical structural references. `form.observed` keeps snapshot-only captured state. Excel inspection saves a private workbook copy with `SaveCopyAs`, reads root dimensions from the persisted UserForm MS-OFORMS `DisplayedSize`, and places them in inspection `client_width` / `client_height` fields; those transport fields are not read from VBFrame `ClientWidth` / `ClientHeight`, outer Designer size, or runtime `InsideWidth` / `InsideHeight`. Projection copies captured `DisplayedSize` into direct `form.width` / `form.height` authoring fields only when present, and `observed` is never an authoring fallback. Excel import/export may normalize `DisplayedSize`, so snapshots report the actual persisted dimensions and do not guarantee exact round-trip equality with authored points. This behavior is separate from pure-Go nearest-integer HIMETRIC rounding. The removed `form.build` aliases are invalid. Persisted `warnings` are limited to form-local snapshot warnings; operational command warnings such as `save_required` remain only in the command result. The recommended canonical source-controlled artifact for UserForm design is `src/forms/specs/*.yaml`. `form snapshot` does not emit code-behind and cannot capture controls created only by runtime VBA; in `sidecar` mode, `pull` is the command that captures `src/forms/code/*.bas`. Exported `.frm` / `.frx` files remain pull/build artifacts rather than the primary Designer source of truth. Successful command JSON includes the normal workbook/session metadata plus `forms` summary metadata and top-level `output.path` / `output.format`. Like `inspect form`, `form snapshot` may auto-reuse a matching recorded session workbook when `--session` is omitted.

`form build` creates a Designer-backed workbook UserForm from a persisted `xlflow.userform` spec. The path must end in `.json`, `.yaml`, or `.yml`. xlflow validates the raw spec and shared source preflight before Excel opens. Strict validation rejects unknown fields, incorrect value types, invalid fixed values, missing authored control IDs, unsupported built-in properties or types, duplicate IDs, invalid parent references, and known built-in type/ProgID mismatches. Validation failures include spec path/format, optional line and column, and all issues with stable codes and fields. A snapshot may retain an unresolved binary control as `type: Control` with `unsupported: [controlType]`; source validation reports snapshot-only `UFV015`, while build/apply reject that placeholder with `UFV006`. Root `form.width` and `form.height` author persisted MS-OFORMS `DisplayedSize` in points; VBFrame `ClientWidth` / `ClientHeight` are compiler-maintained companion values, not authoring seeds. New forms default omitted axes to 240 by 180 points; applying a spec to an existing form preserves omitted baseline axes. `UFV016` rejects non-finite, negative, or unrepresentable values. Removed `form.build` aliases are invalid fields (`UFV001`); runtime `InsideWidth` / `InsideHeight` are observations and no fixed offset converts them to persisted dimensions. Custom controls with explicit custom `progId` values receive common structural and properties-bag validation, while type-specific behavior is reported as custom/unchecked. Excel-backed `form build` and hidden `form apply` use the shared pure-Go UserForm compiler and `pack.BuildWorkbook`. The bridge saves a private copy of the live target workbook with `SaveCopyAs`; Go compiles the requested form against that baseline. A private Excel instance opens the compiled temporary workbook, exports the compiled component to private `.frm` / companion `.frx` artifacts, and imports it into the target with `VBComponents.Import`. Existing forms are exported as a rollback backup before replacement; a failed import removes partial state and restores the prior component. New-form import failures remove the partial component. The adapter does not write geometry or Designer properties imperatively. Build rejects an existing same-name UserForm with `form_already_exists` unless `--overwrite` is supplied; apply requires an existing form. Neither command may replace a same-name non-UserForm component. Compiler operations retain code-behind and unsupported or opaque Designer state when the requested edits permit it, and fail rather than silently discard state they cannot preserve. Code authority follows `[userform].code_source`. In `sidecar` mode, xlflow synchronizes embedded `.frm` code from `src/forms/code/<FormName>.bas` before build and uses the sidecar when present; `frm` mode keeps code embedded in the `.frm` artifact. After successful build/apply, xlflow exports compatibility `.frm` / `.frx` artifacts back to the configured form source and normalizes the top-level `Caption` from Designer state; in sidecar mode it also exports code-behind to the sidecar path when present. `form build` saves by default. `--no-save` requires `--session` and leaves the live session workbook unsaved for a later explicit save. Weak Designer-backed fields are reported as warnings: `ComboBox` / `ListBox` `list` / `selectedIndex` are observed-only, snapshot fields such as `warnings` / `observed` / `unsupported` are not authoring input, and custom controls remain custom/unchecked.

`form apply` remains a hidden CLI compatibility command; its bridge application path uses the same compiled FormSpec as `form build`.

`form export-image` exports a runtime-rendered workbook UserForm to PNG for visual verification. It follows the same safety model as `inspect form --runtime`: xlflow creates a temporary workbook copy from the current workbook state, loads the form there, optionally invokes `--initializer <method>` with `ThisWorkbook`, shows the form modeless with a unique caption token, captures the matching window, unloads the form, and deletes the temporary workbook copy. `--out` is required and must resolve to `.png`; any other extension fails with `unsupported_image_format` before Excel opens. Existing output files fail with `output_file_exists` unless `--overwrite` is set. Success JSON includes normal workbook/session metadata plus top-level `target`, `forms`, `output`, and `warnings`. `target` includes `kind=file|live_session`, workbook `path`, `form`, and `capture_state="temporary_copy"`. `forms` includes the form `name`, `basis="runtime"`, and optional `initializer`. `output` includes `path`, `format="png"`, optional `created_parent_dirs`, and image dimensions when available. The command always warns that it executed `UserForm_Initialize`, warns when an explicit initializer was invoked, and marks the capture path experimental because it depends on Windows desktop Excel GUI behavior.

`pull` exports standard modules, class modules, userforms, and workbook document modules into the configured source directories. Userforms may emit both `.frm` and `.frx` artifacts. When `[userform].code_source = "sidecar"`, `pull` also writes UserForm code-behind sidecars to `src/forms/code/<FormName>.bas` when the form module contains VBA lines; when `code_source = "frm"`, it leaves code-behind inside `.frm`. Document modules are exported as source text suitable for linting and re-import. Source-controlled `.bas`, `.cls`, and `.frm` files are UTF-8 without BOM. Excel/VBIDE import and export files are treated as CP932 at the bridge boundary, and `pull` converts exported text to UTF-8 before writing the source tree. With `[vba.line_numbers].enabled=true`, `pull` strips only xlflow-generated physical line-number prefixes from exports so tracked source remains unnumbered. The generated format is a fixed-width, space-padded line number followed by two spaces and never includes a colon. `pull` stops without rewriting a component when numeric `GoTo`, `GoSub`, or `Resume` targets, or pre-existing/mismatched numeric labels, make stripping unsafe. This behavior has no `pull` CLI flag. Pulled UserForm `.frm` artifacts also normalize the top-level `Caption` line from the live Designer state so tracked form text stays consistent with the workbook's design-time caption even when Excel exports stale default names. When `[vba].folders=true`, xlflow reads Rubberduck-style `@Folder("A.B")` annotations near the top of each component and exports nested files under the configured type root, for example `src/modules/A/B/Main.bas`. Before re-export, `pull` removes existing exported `.bas`, `.cls`, `.frm`, and `.frx` files under the configured source roots so moved components do not leave stale paths behind. `pull --session` exports from the workbook opened by `session start` or adopted by `session attach`. `pull --formulas` runs the normal VBA pull first and, only if it succeeds, runs the same extraction as `formulas pull` against the saved configured workbook path and writes `formulas/`. Successful JSON adds `output.formulas` with `dir`, `manifest`, `sheet_count`, `formula_region_count`, `parse_status_summary`, and `defined_name_count`. `pull --session --formulas` still extracts formulas from the saved workbook file after the session-backed VBA export; it warns that unsaved live-session formula changes require `xlflow save --json` before formula snapshots can reflect them. If the formula step fails after a successful VBA pull, the command preserves the successful pull result, adds a `pull_formulas_failed` warning, and includes `output.formulas_error`. When workbook UserForms are detected, `pull` adds top-level `warnings` / `hints` explaining that `.frm` text may not fully reflect layout, `.frx`, or Designer-backed state.

`pull` defaults to `--backend auto`. On Windows it selects Excel for explicit session intent, a valid matching live session, a configured workbook reported open by Restart Manager, an indeterminate open-state probe, compatibility `frm` UserForm code authority, or an Excel-supported format outside the file backend; otherwise a supported closed `.xlsm` uses the pure-Go backend. Closed sidecar UserForm projects select file only after the saved Designer state can be parsed and projected completely. Open-workbook and indeterminate-probe auto selections require attachment to an existing matching workbook so unsaved VBE state remains authoritative; an indeterminate probe never opens a second saved copy. Explicit `excel` retains the existing `.NET` bridge behavior and explicit `file` retains saved-workbook authority without fallback. Successful JSON reports `pull.backend`, `pull.backend_selection`, `pull.selection_reason`, and `pull.source`.

`pull --backend file` is an explicit pure-Go saved-workbook path for `.xlsm`. It reads exactly one `xl/vbaProject.bin` and exports standard, class, and document modules without Excel. In sidecar mode it also matches each UserForm module to one Designer storage, writes canonical `src/forms/specs/<Name>.yaml`, writes code-bearing modules to `src/forms/code/<Name>.bas`, and reconciles stale managed spec/code artifacts transactionally with the other modules. Compatibility `.frm` / `.frx` files remain unmanaged, and every emitted FormSpec carries the persistent `compatibility_artifact_unsynchronized` warning. The marker does not block canonical FormSpec plus sidecar file push; .frm code or compatibility artifacts remain subject to FRM201 when selected as import authority. Supported embedded BMP/JPEG pictures are emitted below src/forms/assets with content-addressed names. Existing assets are not automatically removed; file push loads, validates, and fingerprints only assets referenced by canonical FormSpecs, while unreferenced assets are retained and ignored. `frm` code authority and malformed, unsupported, or inconsistent Designer state fail before publication. The backend never falls back to Excel and cannot be combined with `--session`. A matching session record produces `file_pull_live_session_ignored`; saved workbook state remains authoritative. Both backends preserve folder and line-number semantics. Successful JSON adds top-level `pull.backend` and `pull.source`; the file backend also reports `code_page` and module counts. See `docs/specs/file-pull.md`.

`formulas pull` extracts worksheet formulas and defined names from a `.xlsx` / `.xlsm` workbook into `formulas/` without opening Excel. By default it uses the configured `[excel].path`; `--src <workbook>` overrides the source workbook and allows the command to run outside an xlflow workspace without loading `xlflow.toml`. `--out <dir>` overrides the output directory and defaults to `formulas`. It reads OOXML workbook, relationship, and worksheet parts directly, writes `manifest.json`, `names.jsonl`, and per-sheet `sheets/*.regions.jsonl` under the output directory, and replaces stale generated formula snapshot files on success. `.xlsb` is rejected with `workbook_format_unsupported` because the command is a direct OOXML package reader. The command uses region-based JSONL by default: contiguous formulas in the same column with the same normalized R1C1-like pattern are grouped, OOXML shared formula groups are coalesced into logical formula regions when only storage metadata differs, and unsupported formulas are preserved as raw formula entries with `partial` or `failed` parse status. Cached calculated values are not emitted. Successful JSON uses `command="formulas pull"`, top-level `workbook.path`, and top-level `output.dir`, `output.manifest`, `output.sheet_count`, `output.formula_region_count`, `output.parse_status_summary`, and `output.defined_name_count`. See `docs/specs/formula-versioning.md` for the stable file schema.

`formulas inspect` reads an existing formula snapshot directory and prints a read-only view of workbook formula regions. It defaults to `--summary` and `--dir formulas`. The command supports exactly one selector among `--summary`, `--sheet <name>`, `--cell <sheet!A1>`, and `--range <sheet!A1:B2>`. Summary output includes per-sheet formula region counts, formula cell counts, parse status counts, notable features, sheet dependencies, and defined names when `names.jsonl` exists. Sheet output lists regions for one sheet. Cell output finds the containing formula region and expands supported normalized R1C1 patterns to an A1 formula at the requested cell. Range output lists overlapping regions. `partial` and `failed` formula rows are displayed as inspectable data rather than command failures. Successful JSON uses `command="formulas inspect"` and `output.formulas_inspect` with `view`, `dir`, `workbook`, and the view-specific `sheet`, `sheets`, `defined_names`, `regions`, `cell`, `region`, `expanded_formula`, or `range` fields. Conflicting or invalid selectors return `formulas_inspect_args_invalid`; missing `manifest.json`, missing referenced region JSONL files, unsupported manifest versions, malformed snapshot JSON, and unknown sheets return `formulas_inspect_failed`.

`push` reads source-controlled `.bas`, `.cls`, and `.frm` files as UTF-8 without BOM, writes CP932 temporary import copies under `.xlflow/tmp/`, and imports those temporary files through VBIDE. `.frx` files are binary userform companions and are copied without text conversion. When `[vba.line_numbers].enabled=true`, `push` adds temporary `Erl` instrumentation only to those import copies; it never adds line numbers to tracked source. Eligible procedure statements receive their physical source line number as a fixed-width, space-padded prefix followed by two spaces, without a colon. Before instrumenting, `push` stops safely if it finds numeric `GoTo`, `GoSub`, or `Resume` targets, or existing numeric labels that could be rewritten; there is no line-number CLI flag. Source enumeration is recursive under each configured `[src]` root. In `sidecar` mode, `src/forms/code/*.bas` is reserved for UserForm code-behind sidecars: those files participate in source fingerprinting but are not imported as standalone standard modules. `src/forms/code` is a flat reserved directory, so subdirectories fail source preflight with issue code `FRM203`. Instead, before Excel opens xlflow synchronizes tracked `.frm` embedded code from the sidecar so `src/forms/code/<FormName>.bas` remains authoritative, then after a `.frm` import succeeds it reapplies that sidecar to the imported UserForm `CodeModule`. If a sidecar contains exported UserForm header lines such as `Attribute VB_Name`, preflight fails with `source_preflight_failed` and issue code `FRM202` before Excel opens instead of synchronizing corrupted `.frm` content. In `sidecar` mode, push also validates `src/forms/specs/*.{yaml,yml,json}` against tracked `.frm` artifacts before Excel opens: the spec filename, `form.name`, `.frm` basename, and `.frm` `Attribute VB_Name` must agree, otherwise preflight fails with `source_preflight_failed` and issue code `FRM201` so xlflow cannot import the wrong Designer-backed form. The Excel push backend continues to reject a marked FormSpec with FRM201 when it imports .frm compatibility state. Canonical FormSpec plus sidecar file push uses the FormSpec as Designer authority and ignores stale .frm/.frx artifacts. In `frm` mode, `.frm` embedded code remains authoritative and `src/forms/code` is ignored. When `[vba].folder_annotation="update"`, xlflow rewrites `@Folder("A.B")` comments in temporary import copies from the file's relative directory below its configured root; the tracked source file itself is not rewritten during `push`. When `folder_annotation="preserve"`, existing annotations are kept as-is; `ignore` disables folder annotation read/write. Before starting Excel, `push` runs fatal source preflight checks for patterns that are known to surface as VBE modal dialogs instead of COM errors, including typographic quote characters, likely C-style quote escapes, VBA logical lines with more than 24 continuation characters, bare `MsgBox` / `InputBox` calls when `XlflowUI.bas` is present, statically-known object/member mismatches such as `Worksheet.DisplayGridlines`, removed legacy helper APIs such as `XlflowLog` / `XlflowSetTraceFile`, contaminated UserForm sidecars that still contain `Attribute VB_*` export headers, unsupported UserForm sidecar subdirectories, and spec/artifact mismatches that would cause a different UserForm name to be imported than the one declared in `src/forms/specs`. Bare native dialogs should normally be migrated to `XlflowUI.MsgBox` / `XlflowUI.InputBox`; intentional human-only native dialogs must be written as `VBA.Interaction.MsgBox` / `VBA.Interaction.InputBox` so the call target is explicit. Recursive source trees are also validated for duplicate VBA component basenames; conflicts fail with `duplicate_module_name` before Excel opens. These failures return `lint_failed`, `analyze_failed`, `source_preflight_failed`, `duplicate_module_name`, or related environment failures, include top-level `issues` and/or `analysis` when applicable, and use validation exit code `1`. By default (or with `--backup=always`), `push` creates a timestamped workbook backup under `.xlflow/backups/<backup-id>/`, writes `metadata.json` beside the copied workbook file, replaces non-document VBA components, updates document modules, runs VBE Compile, saves the workbook, and writes source fingerprints to `.xlflow/state/push.json`. If VBE Compile fails after import, `push` returns `vba_compile_failed` with `error.phase = "compile_vba"` and validation exit code `1`; the workbook is not saved and source fingerprints are not updated. `.NET` bridge compile failures may include top-level `push_diagnostic.kind = "compile"` with dialog metadata, VBE selection location, and non-fatal `location_capture` attempts. When source mapping is verified, `location.line` and `location.end_line` are source-file line numbers, adjusted for exported metadata such as hidden `Attribute VB_*` lines. `column` and `end_column` are omitted unless the VBE selection exposes a source-column value that xlflow can treat as reliable. Session-backed compile failures also report `session.dirty = true` / `save_required = true` because the live workbook has already received the imported source.

If Excel cannot remove an existing non-document component during replacement, `push` fails before importing source with `vba_component_remove_failed` and `error.phase = "remove_non_document_components"`. The error includes the component name, VBIDE type, kind, and HRESULT. Every imported component name is also checked against its source name; an Excel-assigned suffix fails with `vba_component_import_name_mismatch` before compile or save. Other failures after destructive removal/import begins return `vba_component_replacement_failed` with the active replacement phase. Every session-backed replacement failure reports `session.dirty=true`, `save_required=false`, `discard_required=true`, and `vba_component_replacement_partial`, then poisons the session because the live workbook may already be partially replaced. `session status` continues to report the observed dirty state but does not emit `save_required` for discard-poisoned sessions. For a managed session, `session stop` closes the workbook without saving and reports `discarded_unsaved_changes=true`; a fresh session is required before retrying. An external session is detached without closing its workbook and reports that the unsafe changes were not discarded, so the workbook must be closed in Excel without saving.

`push` supports the `.NET` bridge in both explicit `--bridge dotnet` mode and Windows `auto` mode. In `auto`, xlflow uses the `.NET` bridge and does not fall back to PowerShell. The command routes through the `.NET` Excel bridge executable (`xlflow-excel-bridge.exe`) and produces the same envelope fields (`target`, `session`, `workbook`, `source`, `logs`, and `backup` when a pre-push backup was created). The `.NET` bridge implementation handles standard modules, class modules, UserForms (`.frm` / `.frx`), document modules, backup mode, changed-only fingerprinting, sidecar UserForm code-behind synchronization, and Rubberduck folder annotations.

`push --backend file` selects the pure-Go saved-workbook path for `.xlsm` that never starts Excel, COM, VBIDE, or the bridge. When `--backend` is omitted, Linux including WSL and macOS default to `file`, and Windows defaults to `excel`. Explicit choices never fall back. It rebuilds `xl/vbaProject.bin` from the tracked source tree with the pack engine, structurally validates the staged artifact, and replaces the configured workbook atomically. It is rejected with `push_args_invalid` when combined with `--session` or `--no-save`, and with `workbook_format_unsupported` for other workbook formats. Because it overwrites the saved file beneath any live Excel/VBE state, it refuses — before any mutation — when an Office `~$` lock file exists (`push_workbook_open`), when a matching `.xlflow/session.json` record exists (`push_active_session`), when Restart Manager reports the workbook open or the probe is indeterminate on Windows; on Linux/macOS, foreign Windows session records conservatively block mutation without probing Windows. A successful result reports `push.backend="file"`, `push.target="saved_workbook"`, `vbe_validation="not_performed"`, and warning `vbe_validation_skipped`; it asserts structural validity only, not VBE compilation. Backups, folder annotations, Erl line numbers, and push.json delivery metadata keep their bridge contract. File-backend fingerprints additionally include FormSpecs and referenced asset bytes; changed-only skips require a stored fingerprint for the same effective inputs and rebuild conservatively when another backend state does not cover them. Canonical FormSpecs can create supported UserForms and apply Designer edits, including BMP/JPEG pictures on Image controls. Omitted file-push forms remain in the template, independently of the pack topology setting. In sidecar mode, a missing code sidecar preserves existing code, an empty sidecar clears it, and a new form defaults to empty code. Unsupported custom ActiveX operations fail without an Excel fallback. See `docs/specs/file-push.md`.
`push --backend file --preserve-designer` validates FormSpecs while allowing code-behind updates only; it rejects new forms or any Designer stream/storage changes before publication. The flag is rejected with `push_args_invalid` for the Excel backend, and changed-only fingerprints distinguish this policy from normal file push, including in older Excel bridges.

`push --backup=never` skips the workbook backup. `push --fast` is a development-mode shorthand for `--backup=never --changed-only`. `push --changed-only` compares source fingerprints against `.xlflow/state/push.json`; when unchanged, it skips Excel/VBIDE import and returns `source.changed=false`. When changed or state is missing, v1 safely falls back to the normal full component replacement and refreshes the state file after success. The state file also records where the fingerprinted source was delivered: the session identity (`session_id`, with process id and window handle as fallback) when the push attached to a live session, and the saved workbook file stamp (path, last-write ticks, length) when the push saved the workbook. A changed-only push skips import only when the fingerprint matches _and_ the current target is covered by that delivery record: the same live session (matching session identity, with the recorded Excel instance verified to still hold the workbook open through the same resolution order attach uses), or a target whose disk file still carries the recorded post-save stamp. A fresh managed session therefore never skips solely on a stale project-level cache, while repeated pushes to the same session still skip. Legacy state files without delivery evidence never skip. When a matching session is poisoned, or session resolution would land attach on a different running Excel holding the workbook, the skip is refused so the normal attach path can surface the real session error or import into the live workbook. A skipped push reports the session it verified as the target; because the skip does not attach, its workbook `dirty`/`needs_save` and session `dirty`/`save_required`/`live_newer_than_disk` fields are `null` (unknown) rather than definite values. `push --session` forces attachment to the workbook kept open by `xlflow session start` or adopted by `xlflow session attach`. When `--session` is omitted and `.xlflow/session.json` points at the configured workbook, xlflow auto-reuses that matching live session workbook instead of opening a fresh hidden instance. `push --no-save` is allowed only with `--session` and leaves workbook changes unsaved until `xlflow save` or `xlflow session stop`. Human output must distinguish skipped imports, saved workbook updates, and live-session-only updates that have not yet been written back to disk. When source UserForms are detected, `push` adds top-level `warnings` / `hints` about partial `.frm` fidelity; `push --session --no-save` also adds `userform_unsaved_session_state`.

When `[backup.retention].enabled=true`, successful `push` runs automatic backup pruning after the workbook operation only if a new backup was actually created. Automatic pruning does not run after `--backup=never`, `--fast`, unchanged `--changed-only` no-op pushes, failed pushes, backup creation failures, or config loading failures. Pruning is secondary maintenance: deletion failures do not change a successful push exit code and are reported as warnings.

`backup list` lists the available workbook-file backups for the configured workbook. Each result includes backup `id`, `created_at`, `reason`, original workbook path, backup file path, `size_bytes`, and `status="valid"`. The timestamp comes from backup metadata. Invalid backup directories do not block listing valid backups; they are reported as warnings. Directories without `metadata.json` are treated as legacy entries and are excluded from normal rollback/list targets.

`backup prune` previews or deletes managed backup directories under `.xlflow/backups`. At least one explicit condition or include flag is required; running it without `--keep-last`, `--older-than`, `--max-total-size`, `--include-invalid`, or `--include-legacy` fails with `backup_prune_args_invalid` and must not delete every backup implicitly. `--keep-last <n>` protects the newest `n` metadata-backed valid backups from all other prune conditions. `--older-than <duration>` supports non-negative integer durations with `h`, `d`, or `w`. `--max-total-size <size>` supports decimal `KB`, `MB`, and `GB` units and removes oldest unprotected valid backups until the remaining total is within the limit. By default only backups whose `original_workbook_path` matches the configured workbook are considered; `--all-workbooks` evaluates all valid managed entries. `--include-invalid` and `--include-legacy` explicitly include malformed or metadata-less direct child directories of the backup root. `--dry-run` returns the same candidate set without deleting files and reports `freed_bytes=0`.

Manual `backup prune` options are independent of `[backup.retention]`: manual pruning does not require `enabled=true`. Automatic pruning uses only `[backup.retention]`, is always scoped to the configured workbook, never behaves like `--all-workbooks`, and never deletes invalid or legacy entries.

`backup delete --backup <backup-id>` deletes exactly one metadata-backed managed backup directory for the configured workbook. The selector is a backup ID, not a filesystem path. Missing or empty `--backup` fails with `backup_delete_args_invalid`; unknown IDs fail with `backup_not_found`; backups for another workbook fail with `backup_delete_scope_mismatch`; unsafe deletion targets fail with `backup_delete_unsafe_path`.

Backup deletion uses only directories discovered by the managed scanner. It resolves the backup root and target directory to absolute cleaned paths, rejects deleting the backup root itself, rejects traversal outside the root, rejects ambiguous or non-direct child targets, and checks symlink/junction resolution before deleting. Metadata `backup_file_path` values are not trusted as deletion targets.

`rollback --latest` restores the newest backup for the configured workbook. `rollback --backup <backup-id>` restores a specific backup. Before replacing the workbook file, xlflow creates a safety workbook backup with reason `pre-rollback`. Rollback restores only the workbook file and never rewrites `src/` automatically. If an xlflow session for the same workbook is active, rollback fails with `workbook_in_use`. Successful results warn that source files may now be out of sync and hint to run `inspect` and `pull`. When `[backup.retention].enabled=true`, automatic pruning runs only after the safety backup is created and the selected backup is restored successfully; pruning failure is reported as a warning and does not fail the successful rollback.

`session start` opens the configured workbook in Excel and writes `.xlflow/session.json` with process metadata and `owner="managed"`. Session Excel is kept visible even when `excel.visible=false`, because later CLI invocations must reattach to that specific Excel instance through its window handle. xlflow disables events while opening the workbook, but it must keep workbook macros executable afterward so `run --session` and `test --session` can invoke user VBA against the same open workbook. Commands that only inspect or rewrite workbook structure without running user VBA force-disable automation macros before opening. `session attach` searches already-open local Excel workbooks for the configured workbook path and writes `.xlflow/session.json` with `owner="external"` without opening a new Excel process. This is the supported human-centered workflow when a user has already opened the workbook and wants xlflow commands to operate on that live workbook. `session status` reports the same Excel and workbook probes as [project status](#status), along with session ownership, save requirements, and workbook coordination/recovery state. `session status --json` must always include a top-level `session` object; when no matching session is active it succeeds with `session.active=false`. While workbook recovery is required, it does not call unsafe workbook COM APIs: `dirty` is null/unknown, `source_of_truth="uncertain"`, and `discard_required=true`. The `.NET` bridge resolves session workbooks by normalized full path; for add-in workbooks such as `.xlam` that Excel does not include in normal `Workbooks` enumeration, it may additionally query `Workbooks.Item(<file name>)`, but it must still reject the result unless `FullName` matches the configured path. `session stop` normally saves and closes the workbook, quits Excel, and removes the metadata for managed sessions. While recovery is required, plain `session stop` and `save` are blocked. A managed `session stop --discard` closes without saving and clears recovery only after xlflow confirms the owned Excel process ended. For external sessions, `session stop` or `session stop --discard` only removes the session metadata and does not close the workbook, quit Excel, or clear recovery; the result instructs the user to close the workbook in Excel without saving before verified recovery clear. `save` saves the matching live session workbook when `.xlflow/session.json` points at the configured workbook; `save --session` forces that same path and fails if no matching session workbook is running. Phase 1 UserForm detection for `session` / `save` is best-effort: detected forms add warnings/hints, but failure to inspect UserForms does not fail the session command. Like `list forms`, `inspect form`, `form snapshot`, `form build`, `form export-image`, `pull`, `macros`, `export-image`, and `test`, matching recorded session workbooks may be auto-reused when `--session` is omitted.

Before any .NET bridge workbook save, save-as, or save-copy boundary, xlflow removes its transient runtime artifacts: execution mode, runtime version, debug/UI stream, scripted UI response defined names, and generated `XlflowRun_*` / `XlflowUIStream_*` helper modules. These names and components are reserved xlflow state and are never part of the persisted workbook contract. Marker-only cleanup does not require VBProject inspection, but a helper marker or a macro workbook with no runtime marker requires inspection so unmarked helpers left by older xlflow versions cannot pass a save unchecked. If required inspection or cleanup fails, the save fails instead of persisting a possibly headless workbook or temporary harness. `session start` and `session attach` also remove stale transient artifacts from the live workbook and report the resulting dirty/save-required state so a previously affected workbook can be repaired by the next session save. Stopping an external session performs the same live cleanup without saving or closing the user-owned workbook; when cleanup leaves it dirty, the stop result reports `save_required` and the user must save it in Excel.

For multi-step Excel COM verification flows, the preferred contract is to keep one live workbook session open and reuse it for `push`, `run`, `test`, inspect, and save operations instead of reopening Excel for each command. The release-gate shape is `session start -> push --fast --session --no-save -> run/test --session -> save --session -> session stop`. Session-free single commands remain valid when the check is intentionally one-shot or when the user is verifying a saved-file-only path, but repeated workbook-backed commands should default to the session-backed path because it is materially faster and avoids repeated Excel startup costs.

`edit` is a minimal workbook mutation surface for AI-agent development loops. In the MVP it is session-only by policy: `edit cell`, `edit range`, `edit formula`, `edit rows`, `edit columns`, and `edit sheet add` require `--session` and fail with `session_required` instead of silently mutating a saved workbook file or opening a hidden isolated copy. `edit cell` supports exactly one of `--value`, `--formula`, or `--fill`; `edit range` supports exactly one of `--fill` or `--clear contents|formats|all`; `edit formula` supports exactly one of `--formula` or `--formula-r1c1` over one rectangular range; `edit rows` supports `--height`; `edit columns` supports `--width`; `edit sheet add` creates a worksheet named by `--name`, appending after the last worksheet unless exactly one of `--before` or `--after` is provided. `edit sheet add --if-missing` treats an existing worksheet with the same name as success without creating a duplicate. Worksheet names are validated before Excel opens for Excel's common name constraints. `edit formula --formula-r1c1` assigns through Excel `Range.FormulaR1C1` and is the recommended mode for repeated formula regions from `formulas pull`; `edit formula --formula` assigns through Excel `Range.Formula` and follows Excel's normal range assignment semantics. `--events keep|on|off` applies to `edit cell --value`, `edit cell --formula`, and `edit formula`. `edit formula --calculate` calculates the target range after assignment. When xlflow temporarily changes `Application.EnableEvents`, it restores the prior value whenever possible and reports the before/after state in JSON.

`runner install`, `runner remove`, and `runner status` manage the persistent workbook module `XlflowRunner`. In v1 this module is a stable marker for fast-run workflows; argument-free `run --fast` uses direct execution when eligible and otherwise keeps the normal temporary harness path.

The legacy debugging command surface is removed. Workbook-side runtime debugging uses `XlflowDebug.Log`, and machine-readable execution/debug results use `xlflow run --json` or `xlflow test --json`. Source preflight still reports legacy `XlflowLog` and `XlflowSetTraceFile` calls as validation failures so removed helper APIs do not remain in managed source trees.

`run` uses the positional macro argument when provided. Otherwise it uses `project.entry` from `xlflow.toml`. `--input` overrides `excel.path` for one invocation. `--arg` may be repeated and must use explicit prefixes: `string:hello`, `string:`, `int:7`, and `bool:true`. Empty values are valid only for `string:` arguments. Malformed `int:` and `bool:` values are rejected by the CLI before Excel starts and exit with code `2`. `--msgbox`, `--inputbox`, and `--filedialog` may be repeated to provide scripted responses for `XlflowUI.MsgBox`, `XlflowUI.InputBox`, and `XlflowUI` file dialog wrappers. `--msgbox` accepts `abort|cancel|ignore|no|ok|retry|yes` case-insensitively. `--filedialog` uses `kind:dialog-id=value`, where `kind` is one of `get-open`, `file-open`, `save-as`, or `folder`. Repeating the same `kind:dialog-id=value` pair appends additional file dialog values in order, which is how multi-select open dialogs are represented. The reserved value `@cancel` represents an explicit cancel result and must be used alone for that dialog id. Dialog ids use the stable `dialog-id=value` format and are normalized to lowercase ASCII letters/digits separated by `_` before xlflow injects workbook markers. Ids that normalize to an empty value, or multiple ids that collide after normalization such as `confirm save` and `confirm-save`, are rejected before Excel starts. `--ui-stream` is an opt-in observability flag for headless-style runs that stream resolved `XlflowUI` events to stderr while preserving stdout for the final result envelope. The default run never saves. `--save` persists the opened workbook in place after a successful run. `--save-as` writes a copy after a successful run and must keep the same workbook extension as the opened workbook. `--save` and `--save-as` cannot be combined.

`run` supports the `.NET` bridge in both explicit `--bridge dotnet` mode and Windows `auto` mode. In `auto`, `xlflow run --json` uses the `.NET` bridge and does not fall back to PowerShell. The command routes through the `.NET` Excel bridge executable (`xlflow-excel-bridge.exe`) and produces the same envelope fields (`target`, `session`, `workbook`, `macro`, `logs`). The `.NET` bridge implementation handles macro invocation, argument passing, save/save-as operations, and session-aware workbook attachment. When `--session` is used and the workbook is not explicitly saved, the `.NET` bridge reports `dirty=true`, `save_required=true`, and `source_of_truth=live_workbook`. `--msgbox`, `--inputbox`, and `--filedialog` response injection, `--ui-stream` module injection, and `__XLFLOW_DEBUG_PIPE__` injection also work through the `.NET` bridge path. Runtime injection is transactional: if defined-name injection cannot be completed, xlflow rolls back partial injection and does not invoke the target macro.

`run --direct` executes an argument-free macro through `Excel.Run($MacroName)` without injecting the temporary harness module. It cannot be combined with `--arg`, `--ui-stream`, or `--diagnostic`; those combinations fail before Excel starts. Direct runs return weaker VBA diagnostics than the harness path, but default `run` still suppresses Excel-owned VBA runtime error dialogs and routes them back to structured CLI output unless `--gui-compile-errors` is set. `run --fast` uses direct execution when the macro has no CLI arguments and diagnostic mode is not requested; otherwise it falls back to the normal harness. `run --session` forces attachment to the workbook opened by `session start` or adopted by `session attach`. When `--session` is omitted and `.xlflow/session.json` points at the configured workbook, xlflow auto-reuses that matching live session workbook rather than an arbitrary active Excel instance.

`run` performs the same fatal source preflight checks as `push` before Excel starts whenever it targets the configured project workbook, including `--session` runs. If that preflight finds known VBE-dialog-causing source problems, the run fails with validation exit code `1` and top-level `issues` and/or `analysis` instead of launching Excel. `run --push` first imports the configured source tree into the configured workbook through the normal `push` path, then runs the macro only if that push succeeds. Without `--session`, this pre-run push uses the same save-by-default semantics as `xlflow push`; with `--session`, it pushes into the live session workbook with `--no-save` semantics and then runs against that same session. `run --push` cannot be combined with `--input` because the push target is the configured project workbook. `run --headless` is for AI agents, tests, and CI. Before Excel starts, xlflow also scans the configured VBA source tree for GUI boundaries. If any boundary is found, the run fails with `gui_boundary_detected`, exit code `1`, and top-level `gui_boundaries` containing the detected file, line, kind, symbol, severity, message, and suggestion. `run --interactive` is for human-assisted Excel workflows. It runs with Excel visible and alerts enabled so a person can complete dialogs, message boxes, or forms. `--headless` and `--interactive` cannot be combined. `--timeout` defaults to `5m`; if a run exceeds the timeout, xlflow returns `macro_timeout` with exit code `1`, publishes recovery-required state, and warns that a dialog, form, file picker, loop, or VBA mutation may still be active. Running without either mode keeps the legacy behavior except for the timeout.

For `run --headless`, GUI preflight uses the requested macro as the root of a
conservative project call graph. Boundaries owned by procedures that are
definitely unreachable from that root are omitted from the run failure. Static
dynamic targets are treated as possible reachability; unresolved or ambiguous
project dispatch, incomplete parsing, implicit standard-module property
accessors, and boundaries without an identifiable procedure owner retain the
project-wide failure behavior. `inspect-gui`, `lint`, and `doctor` continue to
report the complete project-wide boundary inventory.

`run --diagnostic` is an opt-in compile-first mode for agent debugging. It runs the same preflight checks as normal `run`, then uses the temporary harness path even when `--fast` is set. Before verifying and invoking the macro, xlflow executes VBE Compile for the workbook VBA project. If VBE shows a modal compile dialog, xlflow reads the dialog text as localized opaque text, closes the dialog, reads `ActiveCodePane.GetSelection` when available, and returns `vba_compile_failed` with validation exit code `1`. `--diagnostic` controls this compile/runtime diagnostic behavior; it does not control how much of the collected data is emitted in JSON. In the `.NET` bridge, VBE selection locations use snake_case fields such as `source_path`, `end_line`, and `end_column`, and failed best-effort capture attempts are reported under `run_diagnostic.location_capture` when verbose output is requested. Verified `line` and `end_line` values are source-file line numbers, adjusted for exported metadata lines that VBE hides; column fields are omitted when VBE only reports a whole-line selection. During normal macro invocation, xlflow also suppresses Excel-owned VBA runtime error dialogs by default and returns `run_diagnostic.kind = "runtime"` with the same best-effort location shape when available. `--gui-compile-errors` is the explicit opt-out for both compile and runtime dialog suppression. Diagnostic mode does not automate arbitrary user `MsgBox`, file picker, or UserForm UI; those remain governed by `--headless` and `--interactive`.

Before user VBA starts, `run` injects workbook-scoped reserved names that describe the resolved xlflow execution mode, currently including `__XLFLOW_MODE__` and a runtime helper version marker. New `xlflow new` projects also scaffold `src/modules/Xlflow/XlflowRuntime.bas`, which reads workbook-scoped mode first and falls back to `Environ$("XLFLOW_MODE")` only as a secondary override. Stable helper calls are module-qualified VBA functions such as `XlflowRuntime.ModeName()`, `XlflowRuntime.IsHeadless()`, `XlflowRuntime.IsAgent()`, and `XlflowRuntime.IsTest()`. `run --headless` resolves to `headless`; `run --interactive` resolves to `interactive`; plain `run` defaults to `interactive` unless the xlflow process environment sets `XLFLOW_MODE=interactive|headless|ci|agent|test`. During `run` and `test`, xlflow may also inject additional reserved names for helper modules, including `__XLFLOW_DEBUG_PIPE__` for `XlflowDebug.Log` transport and the existing `XlflowUI` runtime stream markers.

Runtime defined names and generated helper modules exist only inside a live xlflow execution boundary. They must not remain in a workbook saved for later manual use. xlflow compares the persisted workbook before and after macro invocation, so a macro that explicitly saves `ThisWorkbook` while runtime injection is active is followed by a cleaned save after the macro returns even if the macro makes another edit after saving. A failed cleaned save returns `runtime_cleanup_failed` with `error.phase = "save_result"`; it is not reported as a macro-body failure and is not downgraded to a successful run while stale state may remain on disk. A timed-out macro may still be running, so xlflow quarantines the workbook and prohibits persistence until explicit recovery discards or terminates the uncertain Excel state.

New scaffolded projects add `src/modules/Xlflow/XlflowUI.bas` and `src/modules/Xlflow/XlflowDebug.bas`. Existing projects can add the same bundled helper modules later with `init --with-module` during bootstrap or `module install` after bootstrap. `XlflowUI.MsgBox`, `XlflowUI.InputBox`, `XlflowUI.GetOpenFilename`, `XlflowUI.FileDialogOpen`, `XlflowUI.GetSaveAsFilename`, and `XlflowUI.FolderPicker` require a stable dialog id that contains at least one ASCII letter or digit. In interactive mode they delegate to the native VBA or Excel dialog APIs. In headless-like modes (`headless`, `ci`, `agent`, `test`) they resolve scripted responses from xlflow-injected workbook markers keyed by the normalized dialog id. `GetOpenFilename` and `FileDialogOpen` return a Variant string array when `MultiSelect=True`, a single string when exactly one value is resolved, and `False` on cancel. `GetSaveAsFilename` and `FolderPicker` return a single string or `False` on cancel. Missing or invalid scripted responses are deterministic VBA errors owned by `XlflowUI` rather than interactive fallback. `XlflowDebug.Log` is an explicit workbook-side debug wrapper for terminal-visible logging. It always writes to the VBA Immediate Window and, during xlflow `run` or `test`, also mirrors the rendered message to xlflow's stderr/debug envelope.

`run` adds a `macro` object with `name`, `args`, and `duration_ms`. Failed macro runs return `macro_failed` with `error.source`, `error.number`, `error.message`, `error.line` when VBA exposes a non-zero `Erl` value, and `error.phase` when the failed phase is known. Stable run phases are `open_workbook`, `prepare_vbide`, `compile_vba`, `verify_macro`, `inject_harness`, `invoke_runner`, `invoke_macro`, and `save_result`. When Excel exposes enough information to distinguish a missing or invalid target macro from user-code failure, `run` returns `macro_not_found` instead of `macro_failed`; when Excel blocks invocation because macros are disabled by workbook security state, `run` returns `macro_disabled`. If the injected `XlflowRun_*` harness itself cannot be invoked, `run` returns `runner_not_invocable` with `error.phase = "invoke_runner"`; this must not be reported as a target-macro runnability failure. Suppressed runtime error dialogs keep `error.phase = "invoke_macro"` and may populate `error.message` from the localized VBA dialog text. If source files are newer than the saved workbook when an `invoke_macro` macro target failure is diagnosed, `run_diagnostic.likely_cause` and `suggestion` must prefer unpushed-source guidance over generic runtime debugging guidance, including `xlflow push` and `xlflow run --push` as remediation paths. In default `run --json`, failed macro runs keep the compact top-level fields `status`, `command`, `error`, `macro.name`, `macro.duration_ms`, `location`, `session`, `target`, `warnings`, and `suggestion`. The top-level `location` field is promoted from the internal diagnostic namespace when capture succeeds so agents do not need to understand `run_diagnostic` to locate the failing source file, procedure, and line. Default run JSON omits broad bridge/workbook/runtime metadata, debug logs, dialog snapshots, location-capture attempts, worker metadata, and macro argument detail. `run --json --verbose` preserves the detailed diagnostic payload, including `run_diagnostic`, workbook/runtime metadata, and other xlflow-internal troubleshooting fields. Plain-text success output must include the elapsed duration and whether the workbook was saved, copied, left unchanged on disk, or may now differ from disk because a live session workbook was used without an explicit save. When `ui.events` are present, human output also includes a `UI` section summarizing captured dialog activity, and when `debug.events` are present it includes a `Debug` section summarizing `XlflowDebug.Log` lines. Plain-text failure output must use the formatted message `Module line <n> Err <n>: <description>` when line and error number are available, and otherwise omit the `line <n>` segment. Because `run` injects a temporary VBA harness to measure duration while avoiding modal VBA runtime error dialogs, VBIDE access failures return an environment error such as `vbide_access_denied` and exit code `3`.

`--arg` public types are `string`, `int`, `double`, and `bool`. `double` values
must be finite invariant-culture numbers; empty values, locale decimal commas,
`NaN`, and infinities are rejected before Excel starts. PowerShell and .NET
bridges generate equivalent VBA numeric literals for `double` arguments.

`run --no-save` is an explicit alias for the default "leave disk unchanged"
behavior and cannot be combined with `--save` or `--save-as`. On timeout,
xlflow still returns a valid JSON envelope and exit code `1`, but the result
must be treated as `vba_may_still_be_running`; xlflow does not perform
synchronous COM cleanup on that path. xlflow publishes workbook recovery state
before releasing the operation lock and returns top-level
`recovery.required=true` / `recovery.published=true`. Follow-up workbook
commands are blocked with `workbook_recovery_required`; `--wait` does not bypass
that state. A managed session must use `session stop --discard`, process cleanup,
or another explicit recovery path rather than saving the uncertain workbook.

`run` no longer provides a separate helper-based debugging path. Runtime debug detail comes from `XlflowDebug.Log`, which writes Immediate Window output and, during xlflow execution, also emits structured `debug.events` in the final JSON envelope plus realtime stderr debug lines. If a failed run has insufficient context, callers should add `XlflowDebug.Log` near procedure entry, important branches, external file access, destructive operations, and error handlers, then rerun with `xlflow run --json`.

`test` resolves the runtime execution mode to `test` before user VBA starts and injects the same workbook-scoped runtime markers used by `run`. New scaffolded projects can branch inside tests with `XlflowRuntime.IsTest()` or inspect the string value with `XlflowRuntime.ModeName()`. `test` also accepts the same repeated `--msgbox`, `--inputbox`, and `--filedialog` flags as `run`, plus `--ui-stream` for realtime stderr streaming of resolved `XlflowUI` events while tests are running. `test --visible` is a per-command Excel window override for GUI-bound integration APIs such as `Application.OnKey`: for non-session runs, effective visibility is `[excel].visible || --visible`. It does not change runtime mode, scripted UI handling, or JSON result contracts. With `--session`, the command attaches to the existing Excel instance and does not alter its visibility; managed sessions started by `session start` are already visible. As with `run`, the workbook-scoped marker is the primary contract and `Environ$("XLFLOW_MODE")` remains only a secondary fallback for manual helper adoption in older projects.

`test list --json` is a source-only discovery command for editor integrations. It does not open Excel, execute VBA, attach to a session, or inspect the workbook VBIDE state. It scans configured standard `.bas` source modules with the Go VBA source pipeline and lists public `Sub` procedures named `Test*` or `*_Test`, including Unicode VBA identifiers. Parameterless tests remain one item with `id` and `qualified_name` in `<Module>.<Procedure>` form. Parameterized tests must use one or more directly attached `@TestCase(...)` annotations, and each annotation expands to an independent item with `id` and `qualified_name` in `<Module>.<Procedure>[<case>]` form. `@TestCase("name"; args...)` creates a named case whose `case_id` is `name`; unnamed cases use a lexical canonical form of the literal arguments. Initial canonicalization normalizes whitespace, string escaping, booleans, `Empty`, `Null`, and date delimiters, but does not make semantically equivalent numeric spellings such as `1.0` and `1#` identical. Supported `@TestCase` literals are integer, floating-point/scientific notation, string, `True`, `False`, `Empty`, `Null`, and VBA date literals. Constants, enum members, function calls, member expressions, arrays, object creation, workbook references, object parameters, arrays, `ByRef`, `Optional`, and `ParamArray` are rejected with `error.code="invalid_test_case"`. `@Tag("name")`, `@ExpectedError(...)`, `@Skip[("reason")]`, `@Todo[("reason")]`, and `@TestCase(...)` comment annotations directly above a test are collected using the same upward scan semantics as workbook-backed test discovery. Successful JSON uses the normal envelope with `command="test list"` and `tests.root`, `tests.summary.files`, `tests.summary.tests`, and `tests.items[]` containing `id`, `module`, `name`, `qualified_name`, `qualified_procedure`, `source_path`, `line`, `procedure_line`, `tags`, optional `case_id`, optional `arguments`, optional `annotation_line`, optional `expected_error`, optional `status_hint`, optional `skip`, and optional `todo`. `arguments[]` contains the declared parameter `type` and parsed JSON `value`. `expected_error` contains `number` plus optional `description` and `source`. `status_hint` is `skipped` for `@Skip` and `todo` for `@Todo`; `skip` and `todo` contain optional `reason`. `source_path` is project-relative and lines are 1-based. WSL runs keep `test list` local because it is source-only; workbook-backed `test` delegates to Windows only with explicit opt-in.

`test` supports the `.NET` bridge in both explicit `--bridge dotnet` mode and Windows `auto` mode. In `auto`, xlflow uses the `.NET` bridge and does not fall back to PowerShell. The command routes through the `.NET` Excel bridge executable (`xlflow-excel-bridge.exe`) and produces the same envelope fields (`target`, `session`, `workbook`, `tests`, `logs`). The `.NET` bridge implementation handles test discovery (`Test*`/`*_Test`, including Unicode VBA procedure names), stable `id` / `qualified_name` emission, `@Tag`, `@ExpectedError`, `@Skip`, and `@Todo` annotation collection, lifecycle hooks (`BeforeAll`/`AfterAll`/`BeforeEach`/`AfterEach`), test filtering (by qualified name, unique unqualified name, module, and tag), test runner VBA code generation with per-module hook wrappers and one bounded `RunTest_<index>` wrapper per executable test case, inconclusive detection (`vbObjectError + 516`), runtime injection, UI stream injection, and session-aware workbook attachment. Runtime injection is transactional: if defined-name injection cannot be completed, xlflow rolls back partial injection and does not execute tests.

`export-image` opens the target workbook through the same session-aware Excel bridge as other workbook-backed commands and exports one worksheet range to PNG using Excel's visual copy path. `--sheet` and `--range` are required. When `[workbook]` is omitted, the command targets `excel.path`; when `--session` is omitted and `.xlflow/session.json` points at that same workbook, xlflow auto-reuses the live session workbook. Without `--out` or `--output-dir`, the default output path is `.xlflow/artifacts/images/<workbook-name>/<sheet>_<range>_<timestamp>.png`. `--out` is the full output path, `--output-dir` chooses only the directory, and `--name` chooses only the filename. Parent directories are created automatically. Existing files fail with `output_file_exists` unless `--overwrite` is set. Only PNG is supported in v1; unsupported format requests fail with `unsupported_image_format`. Success JSON includes top-level `target`, `output`, and optional `warnings`, plus normal workbook session metadata. `target` includes `kind=file|live_session`, workbook path, sheet, and range. `output` includes `path`, `format`, `default`, optional `created_parent_dirs`, and image dimensions when available. Cleanup failures after a successful export are reported as warnings rather than turning the export into a failure.

`fmt` is a source-only, conservative, non-destructive VBA formatter backed by `tree-sitter-vba` structure analysis. It targets `.bas` and `.cls` files under configured project source directories and `tests/`; `.frm` files are skipped. At most one mode flag (`--write`, `--check`, or `--diff`) is allowed per invocation. When no mode flag is set, `fmt` runs in inspect mode and reports whether files would be changed without modifying them. `--stdin` reads VBA source from stdin (`.bas` assumed) and writes formatted output to stdout; it cannot be combined with other mode flags or `--line-numbers`. When `--stdin` is combined with `--json`, the JSON envelope is written to stdout instead of formatted text; the envelope contains `output.changed` / `output.unchanged` summary fields but does not include the formatted source body. Parser errors in `--stdin` return `fmt_failed`. `--check` returns exit code `1` when unformatted files are detected. `--diff` writes unified diffs to the logs and returns exit code `0` even when changes exist. `--write` persists formatted output back to source files. Operator spacing is enabled by default through `[fmt].operator_spacing = true`; it normalizes spacing around safe binary assignment, comparison, arithmetic, string-concatenation, and logical operators using parser/token context. The operator pass must preserve `:=` named arguments, type-declaration suffixes, strings, comments, class metadata, attributes, preprocessor directives, and line-continuation statements. Unsafe or ambiguous operator contexts are skipped rather than guessed. Declaration spacing is enabled by default through `[fmt].declaration_spacing = true`; it normalizes supported `Dim`, `Private`, `Public`, `Friend`, `Static`, `Const`, `Sub`, `Function`, and `Property Get`/`Let`/`Set` declaration whitespace, including `As`, `As New`, declaration commas, parameter commas, procedure return `As`, and declaration/default initializer `=` spacing. The declaration pass must preserve type-declaration suffixes, strings, comments, class metadata, attributes, preprocessor directives, `Declare` statements, fixed-length string declarations, and line-continuation statements. Unsupported or ambiguous declaration shapes are skipped rather than guessed. Keyword casing is enabled by default through `[fmt].keyword_casing = true`; it normalizes curated VBA keywords such as `Option`, `Dim`, `If`, `Then`, `End`, and logical/operator keywords while leaving member-access identifiers to the built-in pass. Built-in casing is enabled by default through `[fmt].builtin_casing = true`; it normalizes curated known VBA/Excel/Office globals, constants, types, and safely resolved member names such as `MsgBox`, `vbExclamation`, `Worksheet`, `Cells`, `End`, `Row`, and `xlUp`. The casing passes must preserve strings, comments, class metadata, attributes, preprocessor directives, `Declare` statements, explicit line-continuation statements, unsupported `.frm` designer sections, user-defined identifiers, and ambiguous member names. `--line-numbers` follows the same contract: without `--write`, `fmt --line-numbers ...` only reports the prospective numbering changes; with `--write`, it applies them to disk. `--line-numbers` controls explicit VBA line-number handling with `preserve`, `add`, `remove`, and `renumber`; the default policy is `preserve`, so plain `fmt` does not inject line numbers automatically. `add` numbers supported executable statements with a stable `10`/`10` sequence, but it must not number `Select Case`, `Case` / `Case Else`, or `End Select` control lines, and it must only number the first physical line of an explicit line-continuation statement. `remove` strips supported numeric line prefixes, and `renumber` normalizes supported numbered statements to the same stable sequence. When numeric `GoTo`/`Gosub`/`Resume` label targets make removal or renumbering ambiguous, the formatter must leave the source unchanged for that transformation and report a warning instead of guessing. Success JSON includes top-level `target` with `kind="source"`, `path` reflecting the resolved search scope, and `description="source files"`, plus `output` with `mode`, `changed`, `unchanged`, `skipped`, `total`, optional `changed_paths`, `skipped_paths`, `skipped_reasons`, and nested `line_numbers`. `output.line_numbers` always contains `mode` and `applied`; in `write` mode it also contains optional `files_changed`, `lines_added`, `lines_removed`, and `lines_renumbered`, while inspect/check/diff modes use the prospective fields `files_to_change`, `lines_to_add`, `lines_to_remove`, and `lines_to_renumber`. `output.line_numbers.warnings` remains optional in every mode. Skipped files produce warnings, including unsupported extensions and parser-error skips for files that cannot be formatted safely. Formatting is deterministic and idempotent: running `fmt` twice produces the same result. The formatter uses 4-space indentation derived from VBA block structure, strips trailing whitespace, normalizes blank lines, preserves class module metadata (`VERSION`, `BEGIN`/`END`, `MultiUse`, and `Attribute VB_*` lines) verbatim, and preserves existing line numbers where possible under the default policy. `.frm` files specified by explicit path are skipped rather than formatted.

`analyze` scans configured source directories without Excel COM for runtime-risk patterns. Its internal procedure-effect summary follows uniquely resolved, reachable project-local calls; ambiguous, unresolved, external, and dynamically bound calls do not establish propagated effects. `VBA203` prefers a matching same-module Push/Pop or Push/Restore helper pair and may use a direct or propagated restore from either same-module alias. A cross-module pair is accepted only when exactly one candidate is a non-private procedure in a standard module; class, document, and UserForm procedures do not establish a receiver-less cross-module pair. Ambiguous or missing pairs remain findings. Batch-only `VBA221` adds one caller-context warning per Application property when a direct resolved callee has a direct `VBA203` leak origin; it names the origin and callee uncertainty but does not repeat a transitive leak at ancestor callers. Batch-only `VBA222` checks public function/property return types, parameters, and custom event parameters against project declarations plus the embedded/generated TypeLib database. Standard modules and `VB_Exposed=True` classes/interfaces are public API surfaces; private or unexposed project types, ambiguous types, and unresolved external types are reported conservatively. Host-required event handlers are excluded. `VBA224` performs conservative procedure-local source-to-sink analysis for non-process APIs and adds optional `data_flow` context. `VBA225` reports confirmed cell-by-cell Excel object-model work inside non-trivial loops, while bulk transfers and statically provable short loops are exempt. `VBA228` reports only definite project-local ByRef type or array-shape mismatches rejected by the VBE; it is unsuppressible and blocks source preflight. `VBA236` owns process-launch safety and adds optional `command_execution` context; unknown origins remain general process-launch risk rather than a confirmed injection claim. `VBA238` reports loop-invariant Excel member-chain resolution that can be hoisted into a cached local, `VBA239` reports procedure-local unsafe SQL construction, `VBA241` reports repeated `ReDim Preserve` copies inside reachable loops, and opt-in `VBA242` reports expensive operations over full-row, full-column, full-sheet, or unbounded `UsedRange` targets. Opt-in `VBA240` indexes module-level mutable state across standard, class, document, and UserForm modules, reports structural lifecycle coupling, and adds informational `analysis_metrics.module_state`; fan-in counts alone do not trigger a finding. It returns top-level `analysis`, optional `analysis_metrics`, and findings with the standard fields and rule-specific contexts. The command returns exit code `1` when one or more findings have `error`, unknown, or empty severity; warning- and information-level findings remain in the output with status `ok` and exit code `0`. Analysis metrics do not affect the exit code.

Standalone `analyze --json` adds a top-level `analysis_outcome` after analysis
completes. `clean` means zero findings. `findings` means all findings are
nonblocking. Both use status `ok`, exit code `0`, and `error: null`.
`blocking_findings` means the existing severity gate failed. It retains status
`failed`, exit code `1`, and `error.code = "analyze_failed"`. Configuration,
source preflight, and analysis execution failures omit `analysis_outcome` and
retain their existing status, exit codes, and error envelopes. Other commands,
including `check` and `push`, omit the field.

Agents can continue validation on `clean`, review `analysis` on `findings`,
and address blocking diagnostics before proceeding on `blocking_findings`.
On a failed run without an outcome, consult `error.code` and the exit code.
For older xlflow binaries, use the existing envelope and exit code together.

`analyze --performance-log` is an opt-in, developer-facing observability flag.
It writes line-oriented performance records to stderr and never adds profiling
data to the `--json` stdout envelope. A record uses the fixed operation name
`operation="analyze/stage"` and includes the stage, elapsed duration, call
count, result count, and outcome (`ok`, `error`, or `canceled`). The measured
stages are `source_discovery`, `file_read`, `parse`, `procedure_ir`, `cfg`,
`effect_summaries`, `object_procedure_summaries`, `object_entry_states`,
`project_context`, `project_context_indexes`, `project_symbols`, `typedb_load`,
`project_wide_diagnostics`, `procedure_local_diagnostics`, `byref_diagnostics`,
`typed_excel_diagnostics`, `compile_equivalent_diagnostics`, and
`suppression_and_finalize`; the complete operation is reported as
`analyze_total`. These are the canonical CLI labels.

The `procedure_local_diagnostics` stage remains the parent for procedure-local
work. When profiling is enabled, its aggregate is additionally attributed to
the following semantic-domain stages:
`procedure_local/source_scan`, `procedure_local/runtime`,
`procedure_local/array`, `procedure_local/object`,
`procedure_local/dictionary`, `procedure_local/error`,
`procedure_local/dataflow`, `procedure_local/resource`,
`procedure_local/excel`, `procedure_local/application_state`, and
`procedure_local/other`. Domain records are aggregate records; they do not
create one timer or record per procedure. Typed Excel, object summary/entry
state, and project-context index work keep their existing top-level stages.
When procedures run in parallel, a domain's elapsed value is the cumulative
worker time and is not an additive partition of the parent's wall time; domain
values may therefore exceed the parent stage's elapsed value.
The `procedure_local/source_scan` measurement is also a containment measure for
the source-line loop: its elapsed time and result count include nested Excel,
object, and array measurements performed while scanning those lines. Consumers
must not add nested domain values to source-scan values as if they were disjoint.

The performance output also reports workload counters in stable order. Aggregate
workload counters are `file_count`, `procedure_count`, `statement_count`,
`expression_count`, `call_site_count`, `cfg_block_count`, `cfg_edge_count`, and
`project_symbol_count`, `line_count`, and `module_declaration_count`.
Counter records use the existing `operation="analyze/counter"` stderr record
shape; stage records continue to use `operation="analyze/stage"`.
`line_count` uses physical source lines and does not count a terminal newline as
an additional empty line.
Analyzer worklist counters such as `object_summary_evaluations`,
`object_entry_flow_evaluations`, and `byref_diagnostic_passes` may also be
reported when those subsystems run.
Procedure-local profiling also exposes work counters when the corresponding
domain runs. Candidate counters are
`runtime_candidate_procedures`, `array_candidate_procedures`,
`object_candidate_procedures`, `dictionary_candidate_procedures`,
`error_candidate_procedures`, `dataflow_candidate_procedures`,
`resource_candidate_procedures`, `excel_candidate_procedures`, and
`application_state_candidate_procedures`. Traversal counters are
`source_line_scans`, `runtime_cfg_walks`, `array_cfg_walks`,
`dictionary_cfg_walks`, `error_cfg_walks`, `dataflow_cfg_walks`,
`resource_cfg_walks`, and `excel_cfg_walks`; `semantic_kernel_runs` counts
valid semantic-domain kernel invocations. Candidate counters count procedures
that pass the rule gate and are actually analyzed, traversal counters count
started source/CFG traversals, and none of these counters count findings.

Array-domain profiling adds three counters with the following meanings:
`array_kernel_runs` counts canonical `ArrayAnalysisResult` materializations,
`array_cfg_walks` counts started array fixed-point walks, and
`array_projection_runs` counts enabled, applicable array diagnostic projectors.
The array candidate and kernel counters are per procedure analysis revision,
not per rule. With the core array projectors enabled together, the kernel and
main CFG walk remain `1` for an applicable procedure while projection runs
increase for the projectors that are applicable. `VBA241` reads shared facts
without starting another fixed-point walk. An applicable `VBA226` policy may
start its explicitly separate secondary shape pass, which is reflected in
`array_cfg_walks`; this exception does not change the shared result lifetime.
These counters are emitted only in stderr performance records and never count
findings.

Array participant planning adds developer-only counters:
`array_participant_procedures` and `array_local_participants` are the unique
sizes of the local fail-open participant closure,
`array_interprocedural_participants` is the unique size of the bounded
fixed-point closure, and `array_module_effect_participants` is the unique size
of the dedicated module-array effect closure. The general participant closure
is seeded by direct array operations, array parameters/returns,
object-array operations, and module-array accesses, then follows semantically
array-shaped resolved calls, reverse callers, ByRef/return edges, module state,
and initializer or helper edges. The module-array effect closure is narrower:
direct whole-array assignment, `ReDim`, `Erase`, relevant module-array `ByRef`
arguments, and conservative recovered module-array uses seed it, and resolved
or candidate-bounded reverse callers are added only within the same module. Indexed reads and
scalar helper callees do not enter this specialized closure. The fixed-point
work counters are `array_interprocedural_cfg_walks`, which counts CFG walks
actually started by array return/ByRef/module-entry fixed points, and
`array_worklist_revisits`, which excludes each participant's initial visit.
Ambiguous, unresolved, dynamic, recovered, or incomplete inputs fail open at
the smallest known module/SCC/dependency boundary; unknown ownership keeps the
complete-project fallback. Existing `array_candidate_procedures` and
`array_cfg_walks` retain their procedure-local meanings.

Module-array stage telemetry adds
`array_module_invalidation_summaries`,
`array_module_invalidation_cfg_walks`,
`array_module_ready_guard_candidates`, and
`array_module_ready_guard_cfg_walks`. Immutable lookup telemetry adds
`array_calls_by_line_index_builds`, `array_calls_by_line_index_hits`,
`procedure_range_index_builds`, and `procedure_range_index_hits`.
All participant and module-stage counters are additive, deterministic for one
revision, stderr-only telemetry and never appear in normal JSON, LSP, or
diagnostic payloads.

Applicability planning adds additive decision counters for each gated semantic
domain: `planned_runtime_runs` / `skipped_runtime_runs`,
`planned_array_runs` / `skipped_array_runs`,
`planned_object_runs` / `skipped_object_runs`,
`planned_dictionary_runs` / `skipped_dictionary_runs`,
`planned_error_runs` / `skipped_error_runs`,
`planned_dataflow_runs` / `skipped_dataflow_runs`,
`planned_resource_runs` / `skipped_resource_runs`,
`planned_excel_runs` / `skipped_excel_runs`, and
`planned_application_state_runs` / `skipped_application_state_runs`.
Each counter is incremented at most once per procedure/domain decision after
the enabled-rule requirements and immutable feature summary are combined.
`planned_*` includes unknown applicability and any procedure that must remain
conservative; `skipped_*` requires a proof that the enabled domain cannot
produce a finding for that procedure. Candidate, traversal, and kernel
counters retain their existing meaning and are not replaced by planner
counters. Planner counters are emitted only in stderr performance records and
do not alter the normal analyze JSON or LSP schema.

Project capability planning adds build counters for the revision-level semantic
builders: `capability_typedb_builds`, `capability_resolution_builds`,
`capability_effects_builds`,
`capability_array_builds`, `capability_object_builds`,
`capability_dataflow_builds`, `capability_dictionary_builds`,
`capability_application_state_builds`, `capability_event_reentry_builds`,
`capability_public_api_type_index_builds`, and
`capability_excel_loop_symbols_builds`. The planner computes transitive
requirements from enabled diagnostics before construction. A required
capability is built at most once per analysis revision; a capability outside
the plan is not built and reports zero. When capability elapsed stages are
enabled, they use the corresponding `capability_*` stage name and the same
revision scope as the build counter. These values are stderr-only telemetry
and do not appear in normal CLI JSON or LSP diagnostic payloads.

The capability graph is internal and does not add a CLI option, configuration
key, diagnostic ID, or public schema field. Resolution-dependent capabilities
reuse the shared resolved project inputs, and an individual rule must not
construct a hidden project context when its capability was not planned.
Participant filtering remains conservative: ambiguous, dynamic, unresolved,
recovered, or incomplete project evidence expands the affected array closure
to its known candidates, SCC, module-array cluster, or containing module as
available. Only inputs without reliable module/file ownership use the
complete-project fallback. Compile-equivalent diagnostics retain their
existing unconditional availability regardless of optional runtime-analysis
settings.

The main procedure path also reports plan-level counters when profiling is
enabled: `analysis_plans` counts procedure plans executed,
`planned_kernel_runs` counts kernels retained after the plan's dependency
closure, `skipped_kernel_runs` counts enabled kernels proven irrelevant, and
`semantic_results_reused` counts additional diagnostic projections that read an
already materialized immutable result. A result is scoped to one procedure and
analysis revision; these counters do not imply persistent or cross-run
caching. They use the existing `operation="analyze/counter"` stderr shape and
are developer telemetry only. They never appear in normal analysis JSON or LSP
diagnostic payloads.

Revision-scoped semantic query reuse adds the developer-only counters
`semantic_query_hits`, `semantic_query_misses`,
`semantic_query_invalidated_procedures`, and
`semantic_query_recomputed_kernels`. They use the same stderr counter shape
and are scoped to the process-local query store and its immutable revision
dependencies. A query result may be reused only when its procedure fingerprint,
kernel or projection identity, relevant configuration hash, capability or
resolution revision, and recorded dependency edges still match. Body,
signature, resolution, call/effect, module, capability, and relevant
configuration changes invalidate the affected reverse dependency closure;
recovered, ambiguous, dynamic, incomplete, or unknown ownership fails open at
the smallest reliable boundary. Canceled or superseded work publishes no
partial result, and a late older revision cannot overwrite a newer one. These
counters never appear in normal CLI JSON, LSP payloads, corpus snapshots, or
the diagnostic review ledger. The store has no disk, serialization,
cross-process, or cache-file compatibility contract; see
`docs/specs/vba-semantic-query-dag.md` and ADR-0048.

Data-flow planning also reports independent lane decisions and work:
`planned_generic_dataflow_runs` / `skipped_generic_dataflow_runs` for
`VBA224`, `VBA236`, and `VBA239`, and
`planned_http_dataflow_runs` / `skipped_http_dataflow_runs` for `VBA246` and
`VBA247`. `generic_dataflow_kernel_runs` and
`http_dataflow_kernel_runs` count materialized lane results, while
`generic_dataflow_cfg_walks` and `http_dataflow_cfg_walks` count the
corresponding started CFG traversals. A lane is counted once per procedure
decision and materialized at most once per procedure and analysis revision;
an unplanned lane starts neither its CFG walk nor its kernel. Existing
aggregate `dataflow_cfg_walks` and `semantic_kernel_runs` counters remain
compatibility measurements and are not defined as the sum of lane counters.
These records use the same stderr counter shape and never appear in normal
CLI JSON or LSP diagnostic payloads.

The effect-summary stage may additionally report
`effect_summary_worklist_evaluations`,
`effect_summary_max_propagated_facts_per_procedure`, and
`effect_summary_total_propagated_facts`. These counters describe the compact
fixed-point state and worklist activity; they do not count lazily materialized
provenance entries and are not diagnostics.
Large-single-module dimensions are reported by the maximum counters
`max_lines_per_file`, `max_procedures_per_file`,
`max_calls_per_file`, `max_statements_per_procedure`,
`max_cfg_blocks_per_procedure`, and `max_cfg_edges_per_procedure`. Counters
describe the analyzed workload and are not diagnostics. When the flag is
absent, analysis does not start a timer or emit performance records. The flag
is valid only on `analyze`; `check` does not forward or expose analyzer
profiling. Findings, warning order, preflight results, exit codes, and JSON
output are identical with and without the flag.

For `VBA222`, an unresolved external type is reported only when the project and
TypeLib resolution view is complete. Missing, empty, malformed, or partial
generated TypeLib data makes external absence unknown and the unresolved branch
fails open; project-local inaccessible and ambiguous types remain reportable.

`check` runs `lint`, `analyze`, then `doctor`. It continues after lint/analyze findings so source issues and environment status are returned together. JSON output includes top-level `check`, `issues`, `analysis`, optional `analysis_metrics`, and doctor diagnostics. Lint/analyze findings with `error`, unknown, or empty severity return exit code `1`; warning- and information-level findings do not change the successful exit code. Doctor/environment failure returns exit code `3`.

`metrics` is an independent source-only procedure measurement command. It
scans configured source roots and `tests`, applies `[metrics].exclude`, and
returns a versioned `metrics.schema_version = 1` procedure array containing
the twelve core complexity metrics and five additive Boolean-control
measurements defined in
`docs/specs/vba-procedure-complexity-metrics.md`. It does not invoke
`analyze`, add to `analysis_metrics.module_state`, or depend on diagnostic
enablement. Thresholds are opt-in under `[metrics.thresholds]`; each positive
threshold uses a strict `value > threshold` comparison and zero/omitted values
are disabled. Exceeded thresholds produce metrics-specific `MX001` warning
diagnostics, retain the complete metrics payload, return
`error.code = "metrics_threshold_exceeded"`, and exit `1`. With all thresholds
disabled, the command exits `0`. Invalid thresholds or exclusion patterns are
configuration errors and exit `2`; an unrecoverable source parse fails without
publishing partial metrics. Procedure and diagnostic ordering, path
normalization, sidecar/generated-file exclusions, and all counting rules are
specified by [VBA Procedure Complexity Metrics](vba-procedure-complexity-metrics.md).

The same result includes `metrics.hotspots`, a versioned procedure/module
ranking projection defined by
`docs/specs/vba-procedure-and-module-hotspots.md`. Hotspots use the
`percentile_equal_weight_v1` model, expose raw and normalized signal maps, and
rank procedure and module cohorts independently with deterministic tie-breaks.
The report is present even when no selector is configured. `[metrics.hotspots]`
supports independent procedure/module top-N and percentage score thresholds;
top-N and threshold selections are unioned and recorded in `selected_by`.
Selected entities emit metrics-owned `MX002`: top-N-only entries are
informational, while threshold-selected entries are warning-level, set
`error.code = "metrics_hotspot_threshold_exceeded"`, and exit `1` while retaining the
complete metrics and hotspot arrays. Hotspot configuration errors (negative
top-N, non-finite or out-of-range percentages, unknown keys, and malformed
tables) exit `2`. Hotspot scores are maintainability review signals, not
definite analyzer findings, and `MX002` is not inline-suppressible.

When both an `MX001` complexity threshold and a threshold-selected `MX002`
occur, the envelope retains both diagnostic sets in deterministic order:
`MX001` entries first (procedure order, then canonical metric order), followed
by `MX002` procedure entries and then module entries in rank order. The
compatibility error code `metrics_threshold_exceeded` wins whenever at least
one `MX001` is present. `metrics_hotspot_threshold_exceeded` is used only when
hotspot threshold findings are present without an `MX001`; Top-N-only findings
never fail the command.

`VBA229` is a default-enabled, realtime and batch compile-equivalent error for an unresolved type identifier in a procedure-local `Dim` or `Static ... As <Type>` declaration. It uses the production built-in/host/TypeLib and project symbol resolver, including embedded enum groups and class, UserForm, and document-module types, points at the type identifier, cannot be suppressed, and blocks source preflight. A missing, malformed, empty, or partially materialized generated TypeLib manifest leaves absence resolution incomplete: embedded types may still resolve positively, but a lookup miss does not emit `VBA229`. Parameters, return types, and module-level declarations remain outside this rule's v1 scope.

`macros` opens the configured workbook and discovers VBA entrypoints without executing user code. JSON output includes top-level `macros`, where each entry contains `module`, `name`, `qualified_name`, `kind` when available, and `args` when available. `macros --session` reads from the workbook opened by `session start`. Agents should use this command before guessing a `run` target.

`macros` supports the `.NET` bridge in both explicit `--bridge dotnet` mode and Windows `auto` mode. In `auto`, xlflow uses the `.NET` bridge and does not fall back to PowerShell. The command routes through the `.NET` Excel bridge executable (`xlflow-excel-bridge.exe`) and produces the same envelope fields (`target`, `session`, `workbook`, `macros`, `logs`). The `.NET` bridge implementation discovers public, private, friend, and implicit VBA entrypoints, and reports the runner's ability to invoke each one. When `--session` is used, the `.NET` bridge reports session-attached workbook dirty state; if the dirty state cannot be determined, `dirty` and `save_required` default to `true` and `source_of_truth` defaults to `live_workbook`.

`ui button add`, `ui button list`, and `ui button remove` open the configured workbook through the same session-aware Excel bridge as other workbook-backed commands. `--session` forces attachment to the workbook kept open by `xlflow session start`. When `--session` is omitted and `.xlflow/session.json` points at the configured workbook, the commands auto-reuse that matching live session workbook instead of opening a fresh hidden instance. `add` and `remove` save the live session workbook explicitly via `Workbook.Save()` after successful mutation so the session workbook stays open; `list` is read-only and does not save. When `Workbook.Save()` fails after a successful add or remove, the command returns `save_failed` as an environment failure.

`ui button add` adds or updates an xlflow-managed Excel form-control button. The target worksheet is selected by `--sheet`; if it does not exist, the command fails with `sheet_not_found` unless `--create-sheet` is set. `--cell` is the top-left placement anchor, `--text` becomes the button caption, and `--macro` is assigned to the button `OnAction`. `--width` and `--height` are in Excel points and default to `160` and `40`. The stable internal button name is `xlflow.button.<id>`, where `<id>` is the normalized `--id` value or, when omitted, a normalized value derived from `--macro`. Re-running `add` with the same id updates the existing button instead of creating duplicates. `--verify-macro` checks the workbook VBIDE project for the macro before saving; missing macros fail with `macro_not_found`, and unavailable VBIDE access is an environment failure.

`ui button list` reports only xlflow-managed form-control buttons whose internal names start with `xlflow.button.`. When `--sheet` is provided, only that worksheet is inspected and a missing worksheet fails with `sheet_not_found`. `list` does not save the workbook.

`ui button remove` deletes an xlflow-managed form-control button by `--id`, optionally restricted to `--sheet`. Missing worksheets fail with `sheet_not_found`; missing buttons fail with `button_not_found`. `remove` saves the workbook only after a successful deletion.

`inspect` keeps the current saved-workbook behavior by default, but `inspect workbook|sheets|range|used-range|cell --session` reads the live workbook currently attached to the managed xlflow session through Excel COM. Default file-backed inspect continues to return workbook path, name, active sheet when available from file metadata, per-sheet summaries, rectangular range snapshots, single-cell snapshots, and the lightweight saved-file used range. `--session` uses the same target-specific payload shapes but sets `inspect.source="excel_com"` and `inspect.target_info.kind="live_session"` so callers can distinguish live-session reads from saved-file reads. Range-based inspect commands still default to `--max-rows 100` and `--max-cols 30`; when output is clipped they return `truncated=true`, `returned_range`, and a warning. `inspect range` and `inspect used-range` accept `--include-style` in both file-backed and live-session modes to preserve the existing `values` matrix and deterministically add style metadata for the returned range: `style_included=true`, `cells`, `rows`, `columns`, and `merged_ranges`. When `--include-style` is passed, those style blocks are always present; empty selections return empty arrays for the style blocks. When `--include-style` is absent, `style_included` and the style blocks are omitted. File-backed inspect still warns when a matching live session has unsaved changes and now adds hints for `inspect ... --session` and `save --session`. Live-session inspect reports progress on stderr just like other Excel COM-backed commands. Without `--json`, `--format text` is the default human output. `--format markdown` emits Markdown tables, and `--format json` emits the inspect payload only; machine consumers should still prefer the stable top-level `--json` envelope.

`inspect symbols` is source-only and parses exported VBA source with `tree-sitter-vba`; it does not open Excel or inspect workbook state. By default it scans the configured source roots (`src.modules`, `src.classes`, `src.forms`, and `src.workbook`) and reports public/project-level symbols from `.bas`, `.cls`, and `.frm` files. `--path` restricts scanning to one source directory or file, `--module` filters by module name, `--include-private` includes private and local symbols, and `--include-labels` includes labels and numeric line labels. In `[userform].code_source = "sidecar"` projects, matching `src/forms/code/<FormName>.bas` files are associated with form modules and the generated `.frm` artifact is skipped to avoid duplicate code symbols. Successful JSON uses `inspect.target="symbols"`, `inspect.source="tree_sitter_vba"`, `inspect.root`, `inspect.files`, and `inspect.summary`; each file records `moduleName`, `moduleKind`, parse recovery state (`hasError`, `hasMissing`), and symbol locations.

`inspect calls` is source-only and parses exported VBA source with `tree-sitter-vba`; it does not open Excel or inspect workbook state. It reuses the source file and symbol indexing behavior from `inspect symbols`, then reports syntax-level call sites from `.bas`, `.cls`, and `.frm` files. It detects explicit `Call` statements, implicit calls, function calls in expressions, member calls, dotted member chains, named arguments, and `New` expressions without full VBA type inference, COM type library resolution, or host object model binding. `--path` restricts scanning to one source directory or file, `--from` filters calls by caller module/procedure, and `--to` filters calls by callee text/base/member name. Member and built-in-looking calls are included by default; `--include-members` and `--include-builtins` are accepted compatibility flags. Successful JSON uses `inspect.target="calls"`, `inspect.source="tree_sitter_vba"`, `inspect.root`, `inspect.calls`, and `inspect.summary`. Each call records file/module/caller context, callee text and member breakdown, argument count and named arguments, source range, parse recovery state, and conservative resolution status (`matched`, `ambiguous`, `unresolved`, `external`, `builtin_like`, or `member_call`) with matched project-symbol candidates when available.

`impact <Module.Procedure>` is a source-only project-local call-graph query. It never opens Excel. It uses only conservatively `matched` call resolutions; ambiguous, unresolved, external, built-in-like, and dynamic member calls are not turned into dependencies and are summarized under `impact.uncertainty`. The default is `--direction both --depth 1`; `--depth 0` returns only the target. Successful JSON has top-level `impact` with the stable selected target identity, traversal settings, confirmed nodes and call-site edges, direct and transitive callers/callees, affected modules, and detected cycles. Every node and edge includes source location information. `impact_target_not_found` and `impact_target_ambiguous` are validation failures; ambiguity includes every candidate stable identity in `error.details`. Invalid direction/depth arguments are `impact_args_invalid` configuration failures.

`graph dependencies` is a source-only project-local dependency projection and never opens Excel. It reuses the parsed call and symbol facts used by call graph analysis. Successful JSON has top-level `graph` with `target="dependencies"`, stable procedure/module/type nodes, confirmed typed edges (`calls`, `uses_type`, `constructs`, `implements`), source evidence, and separately reported `uncertain_edges`. Module-to-module `calls` edges aggregate their contributing procedure call evidence. `--module` performs a case-insensitive exact source-module filter: its procedures and outbound edges are retained together with referenced target nodes. `--path` restricts the configured source scan in the same way as `impact` and `inspect calls`.

`inspect-gui` scans configured source directories and reports GUI interaction boundaries without opening Excel. JSON output includes top-level `gui_boundaries`. Human output shows each boundary location, kind, symbol, and suggested refactor.

`attach --active` is deprecated. It inspects the current active Excel workbook and verifies that the active workbook path matches configured `excel.path`, but it does not change the connection target for `pull`, `push`, or `run`. It returns an `attach_active_deprecated` warning. Use `session attach` when xlflow should operate on an already-open workbook.

`test` discovers public `Sub` procedures from the workbook VBIDE state whose names start with `Test` or end with `_Test`. By default, non-session execution copies the configured workbook to `.xlflow/test-runs/<run-id>/`, executes against that temporary copy, closes without explicitly saving, and removes the temporary directory after success or failure. Parameterless tests keep stable identifiers in `<Module>.<Procedure>` form, exposed as both `id` and `qualified_name`. Parameterized procedures use `@TestCase(...)` and execute one independent case per annotation with identifiers in `<Module>.<Procedure>[<case>]` form. The runtime discovery and source discovery support the same literal categories, scalar parameter types, named-case syntax, case metadata fields, and `invalid_test_case` validation failures. `--filter` accepts exact case identifiers such as `InvoiceTests.Test_Add[1,2,3]`; filtering by the qualified procedure name such as `InvoiceTests.Test_Add` selects all cases for that procedure. Shells that treat brackets specially require quoting the exact case filter, for example `xlflow test --filter "InvoiceTests.Test_Add[1,2,3]"`. An unqualified procedure name remains accepted only when it resolves to exactly one discovered test item after applying `--module` and `--tag`. Ambiguous unqualified filters fail with `error.code = "ambiguous_test_name"` and `error.details.matches` listing matching qualified names. `--module` filters by exact module name. `--tag` filters by tag attached via `' @Tag("name")` comment lines directly above the test sub. `@Skip` / `@Skip("reason")` marks a discovered test as `skipped`, and `@Todo` / `@Todo("reason")` marks it as `todo`; these tests remain selectable by qualified name, module, and tag, appear in execution results, do not invoke the test body, do not invoke `BeforeEach` / `AfterEach`, and do not fail the command by default. Module-level `BeforeAll` / `AfterAll` hooks run only for modules with at least one selected executable test. A module containing only skipped/todo selected tests produces skipped/todo results without module hook execution. Duplicate `@Skip`, duplicate `@Todo`, or combining `@Skip` and `@Todo` fails with `invalid_test_metadata`. `@ExpectedError(number[, description[, source]])` attached directly above a test requires the test body to raise that VBA error. Error number matching is exact, description matching is exact and case-sensitive, and source matching is exact and case-insensitive. A matching expected-error test passes and includes `expected_error` plus `observed_error` in JSON. Missing or mismatched expected errors fail with `error.code = "expected_error_mismatch"`. Hook failures cannot satisfy `@ExpectedError`; `BeforeAll`, `BeforeEach`, `AfterEach`, and `AfterAll` keep their hook-specific failure codes, and cleanup failures still fail the executable test. `AssertInconclusive` remains `test_inconclusive` before expected-error matching. `--isolation none` uses one temporary workbook for the run, `--isolation module` uses one fresh copy per selected module, and `--isolation test` uses one fresh copy per selected test case. In `test` isolation, `BeforeAll` and `AfterAll` run once per isolated executable test because each executable test receives a complete independent workbook environment; skipped/todo tests still do not execute hooks. `--fail-fast` stops scheduling new tests after the first final failure and is equivalent to `--max-failures 1`; it cannot be combined with `--max-failures`. `--max-failures N` requires `N > 0` and stops scheduling after `N` final failed outcomes. Tests selected but not executed because the limit was reached are emitted with `status = "not_run"` and `reason = "maximum failure count reached"`. `--rerun-failed N` requires `N >= 0` and reruns eligible failed tests up to `N` additional attempts. Correct expected-error passes, skipped, todo, inconclusive, not-run, discovery failures, `BeforeAll` failures, and `AfterAll` failures are not retried. Failed attempts that later pass are final `passed` results with `flaky = true`; `passed` counts include flaky passes and `flaky` is a subset count. Retries are supported only for non-session temporary workbook runs; `--session --rerun-failed N` with `N > 0` fails because live session state cannot guarantee a clean retry baseline. `--no-save` prevents xlflow from explicitly saving the test workbook. Because `test` executes user VBA, xlflow must keep workbook macros executable for both temporary opens and `test --session`. `test --session` runs against the workbook opened by `session start` via the recorded session metadata, supports only `--isolation none`, and `--session --isolation module|test` fails with `unsupported_test_isolation`. `test --session --no-save` suppresses xlflow's final explicit save, but it cannot hide or undo mutations already made to the live workbook. Duplicate discovered test procedures within the same module, duplicate generated case IDs, no discovered tests, missing filter targets, ambiguous filter targets, invalid test metadata, invalid test cases, and VBA test failures are validation failures. The same procedure name may appear in different modules. Excel, COM, VBIDE, PowerShell, and script failures are environment failures. JSON output includes top-level `test_run` metadata with `isolation`, `session`, `temporary_workbook`, `source_workbook`, `workbook_saved`, `cleanup.status`, and `execution`; cleanup failures report `cleanup.path` and `cleanup.message` without hiding test results. `test_run.execution` includes `fail_fast`, optional `max_failures`, `rerun_failed`, `stopped_early`, and optional `stop_reason`.

If test execution or its bridge worker times out after Excel work begins, the
result is classified as uncertain in the same way as `run`: xlflow publishes
recovery-required state before releasing the workbook lease, includes top-level
`recovery`, and blocks subsequent workbook commands until explicit recovery.
Source-only `test list` cannot publish or be blocked by workbook recovery.

For session-aware workbooks, `test --session` is the preferred validation path whenever the workbook is already open or when it will be followed by additional workbook-backed commands. Avoid reopening the workbook between `run`, `test`, `save`, and inspect commands unless the specific behavior under test is the reopen boundary itself.

`diff` compares two workbook files and optionally two exported VBA source trees. Workbook inputs must use `.xlsx`, `.xlsm`, `.xltx`, or `.xltm`; `.xlsb` workbook cell diff is rejected with `workbook_format_unsupported`. Workbook state comparison covers sheet additions/removals plus used-range cell values and formulas. VBA comparison is enabled only when both `--vba-before` and `--vba-after` are provided, recursively compares `.bas`, `.cls`, and `.frm` files, ignores other files such as `.frx`, and normalizes CRLF/LF line endings before comparison. Differences are successful command results with exit code `0`; malformed arguments fail with exit code `2`, and unreadable workbooks or source trees fail with exit code `3`.

`.xlsb` support is first-class for Excel COM/VBIDE-backed VBA workflows: `new`, `init`, `pull`, `push`, sessions, `run`, `test`, `save`, backup/rollback, macros, and UserForm operations use the same source layout as `.xlsm` and `.xlam`. Direct file-level worksheet/package features remain limited to OOXML workbooks and must fail with `workbook_format_unsupported` instead of leaking ZIP, XML, or Excelize parser errors.

Text VBA components imported through the VBIDE file API (`.bas`, `.cls`, and
`.frm`) are normalized to CRLF in the temporary import copy. This keeps Excel
from misclassifying LF-only exported class headers; tracked source files remain
UTF-8 and are not rewritten by the import normalization.

`encoding check` recursively checks configured `[src].modules`, `[src].classes`, `[src].forms`, `[src].workbook`, and the legacy top-level `tests/` root for `.bas`, `.cls`, and `.frm` files; `.frx` files are excluded. UserForm `.frm` files are checked even in sidecar mode. When explicit positional paths are supplied, each normalized path must resolve inside a configured managed root and the project root; escaping symlinks or junctions and unsupported extensions are configuration failures. Results are deterministic, duplicate physical paths are removed, and successful JSON uses `source.expected = "utf-8"`, `source.files[]` with project-relative `path` and `status`, and `source.summary` counts. The required format is UTF-8 without BOM. A BOM, UTF-16 BOM, or invalid UTF-8 returns `source_encoding_invalid` with validation exit code `1`, `error.source` set to the first sorted invalid path, `error.details` containing `status`, `reason`, `offset`, `line`, and `byte_column`, and `error.details.files[]` for additional violations. Suggestions include `encoding check`; CP932 conversion is suggested only when the diagnostics contain no BOM or failed CP932 decode, while BOM input is directed to save as UTF-8 without BOM. JSON carries these suggestions in `error.suggestions`, and text output renders them under `Next:`.

`encoding convert --from cp932` is the only supported source conversion in v1. It uses the same managed scope and path checks as `encoding check`. UTF-8 without BOM remains byte-identical; every other selected file must decode strictly as CP932 and is converted to UTF-8 without BOM while retaining line endings and permissions. UTF-8 BOM, UTF-16 BOM, malformed CP932, unreadable files, and unstageable destinations fail before any original is modified. The command stages replacements in the source file's directory, commits them as one transaction, and rolls back already-applied replacements from retained originals when a commit step fails. It leaves no permanent `.bak` files. JSON uses `source.expected`, `source.from`, `source.to`, `source.files[]`, and `source.summary`; statuses include `converted` and `unchanged`. `analyze`, `lint`, `fmt`, `check`, `push`, `pack`, and other parser consumers validate source encoding but never perform implicit conversion. `pack` rejects invalid source before source planning, template payload reading, or `vbaProject.bin` generation. Its preflight resolves configured roots with the same cross-platform separator and absolute-root rules as pack inventory, while explicit `encoding check/convert` paths remain project-contained. `check`, `push`, and other Excel-backed preflight paths reject invalid source before starting Excel or doctor. Encoding conversion is source-only and never starts Excel; on Windows, the CLI serializes its transaction per configured project workbook identity without requiring recovery clearance. Encoding I/O failures are environment errors and path/argument violations are configuration errors.

`fix <path> [<path>...] --rule VB044|VB080|VB084|VB086 [--apply]` runs the shared
document-scoped, same-rule correction provider for explicit files and one
rule. The current working directory must contain `xlflow.toml`. Eligible
files are under configured modules, classes, or workbook source roots, or the
project test root, and must have the `.bas` or `.cls` extension. Under the
configured forms root, the only allowed path is `forms/code/*.bas` when
`[userform].code_source = "sidecar"`; forms assets, specs, and inactive
sidecar paths are rejected even when their extensions look like source. A
`.frm` file is not accepted because its `.frx` sidecar needs a separate
transaction contract. Selected files are read from disk and must be UTF-8
without BOM. The command does not use an open editor buffer, workbook, Excel
COM, or session.

The command respects the existing enabled-rule configuration and inline
suppression behavior; it never enables a rule or changes its default. It uses
the shared `intel` corrections and UTF-16 range application, without TypeDB,
whole-project lint, or ProcedureIR/CFG construction. With no `--apply`, it
previews the result. `--apply` recomputes edits from the current file capture;
the command does not save or reuse a preview plan.

Successful JSON uses `command="fix"` and an `output` object with `mode`
(`preview` or `apply`), project-relative slash-separated `path`, uppercase
`rule`, `changed`, `applied`, `source_sha256`, `result_sha256`, `edits`,
`diagnostics`, and unified `diff`. `changed` means the proposed bytes differ
from the captured source. `applied` is true only when changed bytes were
written; it is false for preview and for an apply with no changes. Each edit
has `range.start` and `range.end` with zero-based UTF-16 `line` and
`character`, plus `new_text`. `diagnostics` retains the associated metadata
from the shared correction provider. Both SHA-256 values cover the exact
captured and proposed file bytes. The hashes identify that invocation's
preview; an apply always captures and analyzes the current file again.

Two or more positional arguments select the batch schema for both preview and
apply, even if aliases deduplicate to one selected file. Resolve and validate
every argument before logical-path deduplication. Deduplicate logical absolute
paths using `sourcepath.Key`, case-folded only on Windows; sort results
case-sensitively by project-relative slash path, using the lexically smallest
relative spelling for duplicate aliases. Batch apply rejects distinct selected paths with
the same physical file identity, including hard-link aliases, before any
publication. Directories, globs, and implicit project discovery are excluded.
Existing managed-path, symlink/reparse-point, and regular-file guards apply to
every selected file.

The batch `output` contains `mode` (`preview` or `apply`), `rule`, `files`
(complete single-file results), and `summary` with `file_count`,
`changed_file_count`, and `edit_count`. Unchanged files remain included. `target`
contains ordered `paths` and `rule`. Every input is validated before logical
deduplication, and captures and analysis run sequentially with each analysis
snapshot retired before the next file. Multiple arguments retain this schema
even if only one unique path remains. One positional argument retains the
existing single-file result shape.

Batch apply captures and computes every selected file before publication. It
validates all targets, including no-ops; a read-only target is rejected only
when its proposed bytes change, so unchanged read-only files remain eligible.
For every changed target, it stages replacement bytes and an original-byte
backup beside that target before publishing any target, preserving permission
bits. No-op batches create no temporary files. After staging, it rechecks every
target's identity, parent, mode, and contents, then verifies each target again
immediately before publication. Staging and backup artifacts use same-directory
`.sourceedit-*.tmp` files. Successful commits and successful rollbacks remove
their temporary artifacts.

If publication fails or cancellation occurs before all changed files publish,
the command restores published targets in reverse order and ignores
cancellation during recovery. Before restoring, it verifies the published
target's identity, mode, and bytes and verifies the original-byte backup. An
external conflict or failed restoration is never knowingly overwritten. If the
parent directory moved or was replaced, or the source-side backup was altered
or is inaccessible, treat that backup path as untrusted. Attempt to persist an
independent copy of the captured original bytes in an OS temporary
`.sourceedit-*.tmp` file with permission mode `0600` (subject to host filesystem semantics), and report its
absolute path as `recovery_path` outside the project. Report an inaccessible or
unremoved source-side artifact separately from the fallback recovery copy. If
all persistence attempts fail, recovery is not guaranteed; report those errors
and affected files. This is best-effort conflict detection, not race-free
compare-and-swap against external writers. Multi-file publication does not
provide simultaneous atomic visibility or crash durability, and process
termination does not trigger automatic recovery.

Apply failures return one error envelope and omit `output`. Failures from the batch transaction use `error.details`, which
contains `committed`, `files`, and `artifacts`. File entries report `path` and
state `unchanged`, `not_applied`, `applied`, `restored`, or `recovery_required`,
with optional `recovery_path`. `committed` is true only when all requested
changes were published; `artifacts` lists retained temporary/recovery paths or paths that could not be inspected or removed. Earlier configuration, ownership, encoding and analysis failures retain their existing error shapes.
Human-readable errors also include transaction states and recovery paths. Core
source-edit paths are absolute; CLI paths are project-relative with `/`
separators except paths outside the project, which remain absolute.

With one positional path, changed bytes retain the existing single-file
publication contract: stage beside the target, then use the platform's native
atomic replacement after rechecking identity, mode, and contents. A mismatch
returns `fix_source_changed`; cancellation or failure before publication cleans
up the staging file. This remains best-effort against external writers and does
not provide crash durability.

`fix` advertises a source-tree mutation capability to consumers through
coordination policy `ResourceSourceTree`, operation `mutate`, and
`ParallelSafe: false`. This metadata does not acquire a source-tree lock or
workbook lease and provides no `--wait` behavior. The target recheck remains
best-effort against external writers.

`fix_args_invalid` and standard missing/invalid project configuration errors
exit `2`. `source_encoding_invalid`, `fix_source_changed`, and
`fix_edits_invalid` exit `1`. Operational failures return `fix_failed` and
exit `3`; cancellation returns `fix_cancelled` and exit `3` after successful
recovery. A rollback failure returns `fix_rollback_failed` with exit `3`,
overriding the triggering stale-state or cancellation error. A post-commit
cleanup failure returns `fix_cleanup_failed` with exit `3` and
`error.details.committed=true`; file states identify the changes that remain
committed. Recovery paths and artifact lists are retained in the structured
error details.

## Configuration

The MVP only auto-discovers `xlflow.toml` from the current working directory. `vba.toml` is intentionally not supported.

```toml
[project]
name = "sample"
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
visible = false
display_alerts = false
bridge = "auto"

[src]
modules = "src/modules"
classes = "src/classes"
forms = "src/forms"
workbook = "src/workbook"

[vba]
folders = true
folder_annotation = "update"
default_component_folders = true

# [vba.line_numbers]
# enabled = true

[userform]
code_source = "sidecar"

[build]
# Source paths are project-root-relative doublestar globs.
exclude = [
  "src/modules/Tests/**",
  "src/modules/Xlflow/XlflowAssert.bas",
]

# [backup.retention]
# enabled = false
# max_count = 20
# max_age_days = 30
# min_keep = 5
# max_total_size_mb = 2048

[lint]
disabled_rules = []
# VB020 unused-local-variable warnings are enabled by default.
# Add "VB020" to disabled_rules if a project intentionally keeps scratch locals.
# Other project-wide lint rules remain disabled by default.
# detect_unused_private_procedures = true # VB021

# Optional local procedure-name constant check (VB044).
# [lint.procedure_name_constant]
# enabled = true
# constant_name = "PROCEDURE_NAME"

[analyze]
disabled_rules = []
# development_http_origins = ["http://dev-api.example.test:8080"]

[metrics]
exclude = []

[metrics.thresholds]
cyclomatic_complexity = 0
max_nesting_depth = 0
statement_count = 0
source_line_count = 0
branch_count = 0
loop_count = 0
goto_count = 0
exit_point_count = 0
parameter_count = 0
byref_parameter_count = 0
local_variable_count = 0
call_fan_out = 0

[metrics.hotspots]
procedure_top_n = 0
module_top_n = 0
procedure_score_threshold = 0
module_score_threshold = 0
```

`[analyze].development_http_origins` is an optional list of exact normalized
HTTP origins used only by `VBA246`. Each value must be an absolute
`http://host[:port]` origin without userinfo, any path (including `/`), query, fragment,
or wildcard; HTTPS entries are invalid. Host casing and IPv6 notation are
normalized, and an explicit default `:80` is removed. `localhost`,
`127.0.0.0/8`, and `::1` are
development origins without configuration. A match suppresses only
`plain_http_credentials`, never credentials in URLs, authorization logging,
TLS/certificate policy, sensitive constants, or download-and-launch findings.

`[build].exclude` defines the source filtering policy used only by the Excel-backed `build` command; it never changes `push` or `pack` source selection. `build` and `pack` share the same read-only source inventory validation, but only `build` applies exclusions to that inventory. Each entry is a project-root-relative `doublestar` glob. Paths and patterns are normalized to `/`, so Windows and WSL separators match identically; absolute paths and patterns that traverse outside the project root are invalid. Matching is component-level: standard, class, and document components match their source file, while a UserForm matches its `.frm` and any associated `.frx`, sidecar code, or persisted spec path. A matching UserForm artifact excludes the whole form component. The resolver reports unmatched patterns as stable `build_exclude_unmatched` warnings, but malformed patterns, unreadable configured source roots or files, incomplete UserForm artifacts, duplicate included VBA component names (case-insensitive across component types), and equal resolved base/output paths are errors before Excel is opened. Included and excluded lists are sorted by normalized source path. `xlflow new` and `xlflow init` pre-populate this list with `src/modules/Tests/**` and `src/modules/Xlflow/XlflowAssert.bas`; these scaffold defaults can be removed when those components are part of a release.

`pack --out <path.xlsm> [--template <path.xlsm> | --blank]` is the stable,
pure-Go source-to-artifact path. `pack --check [--template <path.xlsm> | --blank]`
runs the same source preflight, plan, FormSpec and picture compilation, VBA
generation, and structural readback without requiring `--out` or publishing an
artifact. It creates no output file or destination directory. Pack is
cross-platform, never opens Excel, and never falls back to `build` or `push`.
Standard/class topology is source-authoritative; document topology is
template-authoritative. The shared compiler creates supported UserForms and
edits supported Designer state in check and publish modes. Successful JSON
includes `pack.backend="pure-go"` and `pack.vbe_validation="not_performed"`;
it does not include an experimental marker. The first stable release accepts the former
`--experimental` option as a hidden deprecated no-op. Full source, output,
error, and release-gate contracts are defined in `pack-command.md`.
`pack --preserve-designer` requires template mode, works with `--check`, and
allows code-behind updates only when every existing UserForm Designer stream
and storage record remains identical. It rejects `--blank`, new forms, and
authored Designer changes before publication; the equal-Caption compatibility
repair is disabled in this mode.

`build` defaults its base workbook to `[excel].path` and its output to `build/Release/<base filename>`. The base must exist and use `.xlsm`, `.xlam`, or `.xlsb`; the output uses the same format and is a complete project-local file path, not a directory. `build --dry-run` never opens Excel, creates directories, writes an artifact or manifest, acquires workbook coordination, or delegates from WSL. It returns a v1 `build` manifest with `schema_version=1`, `command="build"`, `backend="excel"`, resolved base/output, included/excluded components, and `validation.vbe_compile="not_run"`.

A non-dry build acquires coordination for both the base and output workbook, rejects Office output locks, output ownership by a live xlflow session, unsafe output replacement, and a dirty matching base session before opening Excel. The bridge creates the output parent directory and a uniquely named, bridge-owned staging directory directly below that parent. It reconstructs the workbook there, requires VBE compilation, saves and closes the staged workbook, confirms Excel cleanup, and verifies the staged artifact is present, non-empty, and readable before publication. The bridge never changes an existing output before those gates pass.

The staging file and final output share a volume. If the output is absent, bridge publication uses a same-volume atomic move and returns `output.publication="atomic_create"`; if it exists, publication uses the operating system's atomic replace API and returns `output.publication="atomic_replace"`. There is no delete-then-copy fallback: inability to guarantee replacement returns `build_output_replace_failed` without modifying the old output. Successful results include `build.source_applied`, `build.vbe_compile`, `build.workbook_saved`, `build.workbook_closed`, `build.excel_cleanup`, and `output.path`, `output.replaced_existing`, `output.publication`, and `output.temporary_cleanup`. `output.temporary_cleanup` has `status="clean"|"failed"` and, when cleanup fails, may include `residual_path` and `error`.

After a successful non-dry artifact publication, xlflow attempts to publish the versioned companion manifest at `<output>.build.json` through the same staging directory and atomic create/replace semantics. The persisted manifest records `schema_version=1`, command/backend, project-relative base/output and component paths, validation state, and artifact publication metadata. JSON responses expose the corresponding contract under `build`, including `build.publication`, `build.manifest.path`, and `build.manifest.published`. The workbook artifact remains authoritative: if only sidecar publication fails, the command remains successful, preserves the newly published workbook, and emits `build_manifest_publish_failed` with `build.manifest.published=false` and an error detail.

Cleanup of the bridge-owned staging directory runs after publication. If it alone fails, the command remains successful, retains the published output, reports `output.temporary_cleanup.status="failed"`, and adds warning `build_temporary_cleanup_failed` with the residual staging path when available. Pre-publication cleanup outcomes are retained in structured error details. `build_output_directory_failed`, `build_output_busy`, `build_temporary_artifact_missing` (including an unreadable staged artifact), and `build_output_replace_failed` are operational failures that preserve an existing output. Uncertain Excel cleanup still publishes workbook recovery quarantine.

`[backup.retention]` controls automatic pruning after successful backup-producing operations. It is disabled by default. `max_count <= 0`, `max_age_days <= 0`, and `max_total_size_mb <= 0` disable their respective limits. `min_keep` must be zero or greater and always protects the newest valid backups when automatic pruning is enabled. Negative values are configuration errors, and `min_keep > max_count` is invalid when `max_count > 0`. If all limits are disabled, automatic pruning performs no deletion, though invalid or legacy entries may still be reported as skipped.

`[metrics]` controls only `xlflow metrics`. `exclude` is a project-root-relative
`doublestar` glob list applied after source discovery; it is normalized to `/`,
deduplicated, and sorted. Absolute patterns and patterns that traverse outside
the project root are invalid. A valid pattern that matches no source emits a
stable `metrics_exclude_unmatched` warning. The setting does not alter
`build`, `push`, `pack`, `lint`, or `analyze` source selection.

`[metrics.thresholds]` accepts the twelve metric names defined in
`docs/specs/vba-procedure-complexity-metrics.md`. Omitted and zero values
disable a threshold; positive values report only `value > threshold`. Negative
values, non-integers, unknown keys, and malformed tables are configuration
errors. Thresholds are evaluated after all metrics are collected and do not
change the raw values. They emit `MX001` warning diagnostics only when
explicitly enabled, so `metrics` does not produce subjective diagnostics by
default. `MX001` is not an analyzer rule and cannot be configured through
`[analyze].disabled_rules` or inline suppression.

`[metrics.hotspots]` controls only the ranking projection embedded in
`xlflow metrics`. `procedure_top_n` and `module_top_n` are non-negative
integers; `0` disables the corresponding top-N selector. Positive
`procedure_score_threshold` and `module_score_threshold` values are inclusive
percentages in `1..100`; `0` disables the corresponding selector. Top-N and
threshold selection are independent and unioned. A threshold-selected entity
emits warning `MX002` and sets `error.code = "metrics_hotspot_threshold_exceeded"`;
top-N-only entities emit informational `MX002` entries. Invalid selector
values, non-finite selector percentages, unknown keys, and malformed tables are
configuration errors and exit `2`; a non-finite computed score is an internal
failure without partial metrics output. The score model, signal vocabulary, normalized percentile rules,
and deterministic ranking contract are defined by
[VBA Procedure and Module Hotspots](vba-procedure-and-module-hotspots.md).

## JSON Envelope

All JSON output uses a stable top-level envelope.

```json
{
  "status": "ok",
  "command": "lint",
  "error": null,
  "logs": []
}
```

`status` is either `ok` or `failed`. `error` is `null` on success and a structured object on failure. Error objects contain `code`, `message`, `source`, `number`, `line`, `phase`, `h_result`, `details`, and `suggestions`. `h_result` is a hex string (e.g. `"0x80040154"`) populated for COM-origin failures. `details` is an object with additional context such as `source` and `stack_trace`. `suggestions` is an array of command names for CLI parse failures such as `unknown_command`. All error fields except `message` are optional and omitted when empty or zero.

`capabilities --json` returns top-level `capabilities` with
`capability_version: 3` and a command-ID map generated from the authoritative
coordination registry. Every command entry contains `cli_paths`,
`resource_scope`, `operation_kind`, `parallel_safe`, `retryable_when_busy`,
`default_wait_policy`, and `recovery_behavior`. Command IDs, paths, and the
meaning of those fields are stable for version 1. New commands and fields may be
added; clients must ignore unknown entries and fields. The endpoint is
project-independent and source-only. Older CLI versions may not provide it, so
integrations must treat an unavailable, invalid, failed, or unsupported-version
response as unavailable advisory metadata, not infer safety from command names.
See `docs/specs/workbook-coordination.md` for the complete capability contract.

On Linux (including WSL) and macOS, `new [workbook]` creates `xlflow.toml`, UTF-8 VBA source
including `ThisWorkbook.bas` and `Sheet1.bas`, and a work copy containing the
scaffold VBA. The default output is `build/Book.xlsm`. A name without an
extension receives `.xlsm`. The command exposes Linux/macOS `--code-page`
with a default of 1252. The selected code page must be supported by blank pack
and is written to both the workbook and `[pack.blank].code_page`.

`new` JSON reports the work copy under `workbook` and `output.path`, with
`output.backend="file"`, `output.code_page`, and
`output.vbe_validation="not_performed"`. Rejections before project setup
include `new_unsupported_workbook_format` for extensions other than `.xlsm`,
`new_excel_required` for `--bridge dotnet`, and
`new_unsupported_code_page` for a numeric code page outside the supported set.
The `--with-skill`, `--agent`, and `--no-update-check` options also apply
to native Linux/macOS creation. Windows and explicitly delegated WSL use Excel for `new`.

On Linux (including WSL) and macOS, `init <workbook.xlsm>` initializes from a saved workbook that
the file pull backend supports. It creates a copy under `build/`, extracts VBA
into the standard source roots, and seeds `[pack.blank].code_page` from the
workbook's VBA project. Both file-based commands complete the scaffold and
optional skill installation in a private staging directory. Publication
takes the project-wide source-tree lease, refuses collisions with existing
workbook, config, source, and skill paths, and rolls back paths it created on
failure. The collision check includes legacy root locations such as
`src/modules/XlflowAssert.bas` because a legacy helper and its scaffolded
counterpart would share a VBA component name. Existing regular `.gitignore`
entries are preserved. Native Linux/macOS
`new` advertises `resource_scope="source_tree"`, `default_backend="file"`,
and `requires_excel=false` in capabilities.

`init` selects its backend by host. Linux (including WSL) and macOS advertise
`default_backend="file"` and `requires_excel=false`. Windows and explicitly delegated WSL advertise
`default_backend="excel"` and `requires_excel=true`. Native Linux/macOS rejects
`--with-module`, `--userform-code-source frm`, `--bridge dotnet`, and workbook
extensions other than `.xlsm` with `init_excel_required` before project setup.
Use Windows Excel for these modes. A workbook rejected by file extraction
returns the corresponding file pull error code in the `init` envelope.

`rules --json` returns top-level `rules` with `schema_version: 2` and an `items`
array sorted by diagnostic ID. The command is project-independent and is
registered in the coordination policy as a source-scoped read operation that is
parallel-safe, does not require Excel, and is not subject to workbook wait or
recovery policy.

Each item publishes the canonical rule `id`, `title`, `description`, `family`,
`category`, `evidence_class`, `compile_equivalent`, `default_severity`,
`supported_severities`, `surfaces`, `scope`, `precision`, `default_enabled`,
`configurable`, `configuration_key`,
`inline_suppressible`, `preflight_blocking`, `realtime`, `fix_available`, and
`documentation_url`. `configuration_key` is empty for a non-configurable rule.
`surfaces` identifies the supported `lint`, `analyze`, and `lsp` projections;
`supported_severities` is constrained by evidence class: compile-equivalent
and runtime-error rules expose only `error`, while advisory evidence classes
expose `warning` or `information` as declared by each rule. Compile-equivalent
errors are unsuppressible and block source preflight; runtime-error errors
remain inline-suppressible and non-blocking because the source may compile and
fail only when the expression executes. Version 2 evolves additively from the
original catalog: new rule
entries and fields may be added, clients must ignore fields and IDs they do not
recognize, and a field removal or incompatible meaning change requires a new
`schema_version`.
Unavailable, failed, malformed, or unsupported-version metadata must be treated
as unknown; a client must not infer that an unknown rule is suppressible.

The registry covers normal `VB...` lint/LSP rules and `VBA...` analyzer rules.
`VBA000` is a synthetic analysis-failure diagnostic rather than a rule, and
UserForm `FRM...` / `UFY...` diagnostics remain outside schema version 2.

Workbook lock contention uses the stable error code `workbook_busy`. It fails
immediately by default and uses the same envelope for every workbook-bound
command, including compact `run --json` failures:

```json
{
  "status": "failed",
  "command": "push",
  "error": {
    "code": "workbook_busy",
    "message": "Another xlflow operation is currently using this workbook.",
    "details": {
      "workbook": "C:\\projects\\sample\\sample.xlsm",
      "operation": "push",
      "resource_scope": "workbook",
      "retryable": true,
      "owner": {
        "pid": 12345,
        "command": "run",
        "operation_kind": "execute",
        "resource_scope": "workbook",
        "started_at": "2026-07-15T09:30:00Z"
      }
    }
  }
}
```

`error.details.workbook` is the canonical diagnostic workbook path,
`operation` identifies the attempted command, and `retryable` comes from its
coordination policy. `owner` is included only when guarded metadata identifies
the current lock holder; it may be omitted or null without changing the busy
result. Owner metadata is diagnostic rather than authoritative, and clients must
not infer that a workbook is free from missing owner details. Human output names
the busy workbook and indicates whether retrying is appropriate.

All commands accept global `--wait` and `--wait-timeout <duration>` options, but
the options are valid only for non-parallel-safe workbook commands whose central
policy is retryable. Immediate failure remains the default. `--wait` uses a
30-second timeout unless a positive override is supplied. A changed
`--wait-timeout` without `--wait` returns `coordination_wait_args_invalid`;
unsupported commands return `coordination_wait_unsupported`, both with exit code
2 before workbook or bridge work starts.

Waiting covers only acquisition of all required workbook locks, not the command
body. Timeout returns `workbook_busy_timeout`; Ctrl+C or context cancellation
returns `workbook_busy_cancelled`. Both use phase `coordination.acquire`, include
`wait_timeout` in error details, and return exit code 3. JSON output contains no
wait progress text; human output prints one concise line after contention is
actually observed.

After acquiring the normal lock, workbook commands check the independent
recovery marker. A current marker returns
`error.code="workbook_recovery_required"`,
`error.phase="coordination.recovery"`, and exit code 3 before the command body
or bridge starts. `error.details` contains the canonical workbook, previous
operation, reason, recorded time, `retryable=false`,
`wait_will_resolve=false`, and context-appropriate `recovery_actions`.
`--wait` never polls, bypasses, or clears recovery state.

```json
{
  "status": "failed",
  "command": "push",
  "error": {
    "code": "workbook_recovery_required",
    "message": "The workbook is in an uncertain Excel state after a previous operation. Explicit recovery is required before this command can run; --wait will not resolve it.",
    "source": "xlflow",
    "phase": "coordination.recovery",
    "details": {
      "workbook": "C:\\projects\\sample\\sample.xlsm",
      "operation": "run",
      "reason": "vba_may_still_be_running",
      "recorded_at": "2026-07-16T09:30:00Z",
      "retryable": false,
      "wait_will_resolve": false,
      "recovery_actions": [
        "xlflow session stop --discard",
        "xlflow process cleanup 23456",
        "xlflow recovery clear",
        "xlflow recovery clear --force"
      ]
    }
  },
  "logs": []
}
```

An operation that detects its own uncertain termination keeps the original
operation failure and adds top-level `recovery` with `required=true`,
`published=true`, `reason`, `operation`, `recorded_at`, and optional
`excel_pid`, `worker_pid`, and session ownership. If the marker cannot be published,
`workbook_recovery_publication_failed` becomes the primary operational error
and preserves the original failure in details. Recovery storage/read failures
return `coordination_recovery_check_failed` and fail closed. An unverifiable
normal clear returns `workbook_recovery_verification_failed`.

For UserForms, `form migrate sidecar`, `form snapshot`, `form build`, hidden
`form apply`, `form export-image`, `inspect form`, `list forms`, `pull`, and
`push` all use this standard workbook coordination contract and may opt into
bounded waiting. A busy result is returned before the leaf handler or Excel
bridge starts. `form new` and source-only rename/delete are intentionally not
wait-capable; the later `push` is the coordinated workbook boundary.

Command-specific fields are added at the top level:

- `diagnostics` for `doctor` (includes `excel.com_activation` which indicates successful `Excel.Application` creation on the STA thread, plus `.NET` bridge `excel.systemprofile_desktop` readiness with per-path `status` values of `exists`, `missing`, `access_denied`, or `unknown`; `doctor --workbook` additionally opens the configured workbook and reports `workbook_openable`; WSL adds `host`, `windows`, and `path_translation`)
- `workbook` and `backup` for Excel file commands
- `source` for commands that write project source files
- `macro` for `run`
- `macros` for `macros`
- `tests` for `test`
- `test_run` for `test`, including `isolation`, `session`, `temporary_workbook`, `source_workbook`, `workbook_saved`, `cleanup` metadata with `status`, plus `path` and `message` when cleanup fails, and `execution` metadata for fail-fast, maximum-failure, and rerun controls
- `diff` for `diff`
- `inspect` for `inspect`
- `issues` for `lint`
- `analysis` for `analyze` and `check`
- `metrics` for `metrics`, with optional metrics-specific `diagnostics` and
  `warnings`
- `check` for `check`
- `capabilities` for command coordination and safety metadata
- `run_diagnostic` for enriched `run` failures
- `push_diagnostic` for enriched `push` compile failures
- `debug` for `run` and `test` debug-log events emitted by `XlflowDebug.Log`
- `target`, `session`, optional `warnings`, and optional `hints` for workbook-state-aware commands
- `output` for `export-image`
- `output` for `form export-image`
- `forms` for `form build`
- `edit` for `edit`
- `process` for `process list` (array of process objects) and `process cleanup` (cleanup result object)
- `recovery` for uncertain operation publication and `recovery clear`
- `project`, `session`, `state`, `coordination`, `warnings`, and `hints` for `status`
- `session` and additive `coordination` for session status metadata and the
  command-start workbook lock/recovery observation
- `runner` for persistent runner module status
- `version` for `version`
- `gui_boundaries` for `inspect-gui`, `run --headless` preflight failures, and `doctor` source summaries
- `ui` for `run --ui-stream` / `test --ui-stream` dialog events and `ui button` commands
- `output` for `fmt` result summaries, `export-image`, `form export-image`, and `form snapshot` paths
- `output` for `fix` mode, file/rule, hashes, edits, associated diagnostics, and unified diff

`run --json` is intentionally more compact than the general envelope shape when the command fails during macro execution. The default run JSON is the stable AI-agent contract and keeps the high-signal fields needed to identify what failed, where it failed, whether the live workbook/session needs saving, and what the next suggested action is. `run --json --verbose` preserves the broader diagnostic payload used for xlflow internals, dialog-watcher debugging, and bug reports.

`fmt` result objects contain `mode` (`"inspect"`, `"write"`, `"check"`, or `"diff"`), `changed`, `unchanged`, `skipped`, `total`, optional `changed_paths`, optional `skipped_paths`, and optional `skipped_reasons`. Each skipped reason contains `path` and `reason` (e.g. `"unsupported extension: .frm"`).

`test` result objects contain `id`, `qualified_name`, `name`, `module`, `status`, `duration_ms`, `qualified_procedure`, `procedure_line`, `tags`, optional `case_id`, optional `arguments`, optional `annotation_line`, optional `reason`, optional `expected_error`, optional `observed_error`, optional `error`, optional `attempts`, optional `flaky`, and optional `attempt_results`. `tags` is always present. `arguments[]` contains the declared parameter `type` and parsed JSON `value` for parameterized cases. `reason` is present for skipped/todo tests when the annotation supplied a reason and for `not_run` tests when early termination prevented execution. `expected_error` contains `number` plus optional `description` and `source`. `observed_error` contains the observed VBA `number`, `source`, and `message` when an expected-error test body raised an error. Executed tests include `attempts`, `flaky`, and `attempt_results`; each attempt result contains `attempt`, `status`, `duration_ms`, and optional `error`.

`status` values are `passed`, `failed`, `skipped`, `todo`, `inconclusive`, and `not_run`. `skipped` and `todo` are produced from non-executed `@Skip` / `@Todo` metadata. `inconclusive` is produced when a test body executes and calls `XlflowAssert.AssertInconclusive`. `not_run` is produced only when early termination prevents a selected test from being scheduled.

`error.code` values for test-level failures include:

- `test_failed` — the test body raised an error or assertion failure.
- `test_inconclusive` — the test called `AssertInconclusive`.
- `expected_error_mismatch` — the test declared `@ExpectedError`, but no error or a different error was raised.
- `before_all_failed` — the module's `BeforeAll` hook failed, causing all tests in that module to fail.
- `after_all_failed` — the module's `AfterAll` hook failed, causing all tests in that module to fail.
- `before_each_failed` — the test's `BeforeEach` hook failed before the test body ran.
- `after_each_failed` — the test's `AfterEach` hook failed during cleanup.

`run` and `test` may return `ui.events`, where each event contains `event`, `kind`, `dialog_id`, `prompt`, `title`, `response_source`, optional `resolved_result`, optional `resolved_value`, `redacted`, `runtime_mode`, and optional `error`. When `--ui-stream` is enabled, these same events are also summarized to stderr in real time. `run` and `test` may also return `debug.events`, where each event contains `event`, `message`, `runtime_mode`, `source`, and optional `error`; `debug.count` reports the total number of captured `XlflowDebug.Log` events and `debug.truncated=true` indicates that xlflow kept only the most recent events in the final envelope. `ui button add` and `ui button remove` return `ui.button` with `id`, `name`, `sheet`, `text`, `macro`, `cell`, `left`, `top`, `width`, `height`, and `updated`. `ui button list` returns `ui.buttons` with the same fields for each managed button.

`diff` result objects contain `summary`, `sheets`, `cells`, and `vba`. Cell diffs contain `sheet`, `address`, `kind`, `before`, and `after`, where `kind` is `value` or `formula`. VBA diffs contain `file`, `kind`, and optional changed line details.

`inspect` returns a top-level `inspect` object with `target`, optional `target_info`, `format`, `source`, and target-specific fields such as `workbook`, `sheets`, `range`, `cell`, `form`, `forms`, `files`, or `calls` plus `summary` for source inspection. Workbook and sheet summaries contain `name`, `index`, `visible`, `used_range`, `row_count`, and `column_count`. Range snapshots contain `sheet`, `range` and/or `used_range`, `returned_range`, `row_count`, `column_count`, `values`, `truncated`, `max_rows`, `max_cols`, and optional `warnings`. When `--include-style` is set on range-based commands, range snapshots deterministically contain `style_included=true` plus `cells`, `rows`, `columns`, and `merged_ranges`; those arrays are empty when the returned range is empty or no merges are present. When `--include-style` is absent, those fields are omitted. Cell snapshots contain `sheet`, `address`, and `value`. Form snapshots contain `name`, `basis`, optional `caption`, optional `width` / `height`, `coordinate_system`, and `controls`; controls include common UI state such as `caption`, `text`, `value`, geometry, visibility, list items, and recursive child controls for supported container controls. For designer inspection, only true top-level controls should appear at the root `controls` array; children belong only under their container's recursive `controls`. Symbol snapshots contain file/module metadata, parse recovery state, and symbols with `name`, `kind`, `visibility`, `module`, `file`, `parent`, source range fields, `signature`, `attributes`, `static`, `returnType`, and `parameters` when available. Call snapshots contain file/module/caller context, callee, arguments, source range, parse recovery state, and resolution. `inspect --format json` keeps this standalone inspect payload shape and adds workbook-state metadata alongside it using top-level `target_state`, `session`, `warnings`, and `hints` fields when present. When exported `.frm` files are present under configured `src.forms`, file-based `inspect workbook|sheets|range|used-range|cell` adds a warning that it inspected the saved workbook file and cannot verify live UserForm Designer/runtime state.

`export-image` success results add top-level `target` and `output`, plus optional top-level `warnings`. `target` contains `kind`, `path`, `sheet`, and `range`. `output` contains `path`, `format`, `default`, optional `created_parent_dirs`, and optional `width_px` / `height_px`. Warning objects contain `code` and `message`.

`form export-image` success results add top-level `target`, `forms`, and `output`, plus optional top-level `warnings`. `target` contains `kind`, `path`, `form`, and `capture_state`. `forms` contains `name`, `basis`, and optional `initializer`. `output` contains `path`, `format`, optional `created_parent_dirs`, and optional `width_px` / `height_px`.

`form build` success results add top-level `target`, `session`, optional `warnings` / `hints`, and `forms`. `forms` contains `name`, `basis`, `action`, `control_count`, `spec_path`, optional `caption`, optional `coordinate_system`, and `overwrite`.

`edit` success results add top-level `edit` alongside the normal workbook-state metadata. `edit` includes `kind`, `sheet`, one selector field (`cell`, `range`, `rows`, or `columns`) when relevant, `mutation`, and optional `events`. `mutation` reports the edited property summary plus affected row/column/cell counts when relevant. For `edit formula`, `edit` also includes `formula_mode`, `formula`, `cells_updated`, and `calculated`; `mutation.formula` includes `formula_mode`, `formula`, `after`, `cells_updated`, and `calculated` for renderers and older edit-summary consumers. For `edit sheet add`, `edit.kind` is `sheet`, `edit.sheet` is the requested worksheet name, `edit.created` reports whether a worksheet was created, and `edit.before` or `edit.after` is included when positioned insertion is requested. Idempotent existing-sheet success includes `edit.created=false` and `edit.message`. `events` is returned for event-aware cell and formula edits and may include `mode`, `enable_events_before`, `enable_events_after`, and `restored`.

`backup list` success results add top-level `backups`. `backups` is an array of valid backup records. Each record contains `id` (string), `created_at` (ISO 8601 timestamp from metadata), `reason` (string such as `before-push` or `pre-rollback`), `workbook` (project-relative or absolute workbook path), `path` (project-relative or absolute backup workbook path), `size_bytes` (integer backup file size), and `status="valid"`. Malformed backup directories are excluded from `backups` and reported via top-level `warnings` with `code="invalid_backup_entry"`, `path`, and diagnostic `reason` / `detail`. Legacy directories without `metadata.json` are excluded from normal output.

`backup prune` success and partial-failure results add top-level `backup_prune` with `dry_run`, `matched`, `deleted`, `failed`, `freed_bytes`, `candidates`, `deleted_entries`, `failed_entries`, `skipped_invalid_entries`, and `skipped_legacy_entries`. Dry-run responses keep matched items in `candidates` and leave `deleted_entries` empty. Real prune responses move successful deletions to `deleted_entries`; each deleted entry contains `id`, `path`, and `freed_bytes`. Candidate entries contain `id`, `path`, `size_bytes`, `status`, `reasons`, and, for valid backups, metadata `created_at` and `reason`. Partial deletion failures are reported in `failed_entries` with `id`, `path`, `code`, and `message`; the command may exit non-success while preserving successful deletion details in the same JSON payload. Automatic prune summaries reuse this field with `automatic=true` and may appear on successful `push` or `rollback` results when entries were deleted, deletion failed, or invalid/legacy entries were skipped.

`backup delete` success results add top-level `backup_delete` with `id`, `path`, and `freed_bytes` for the deleted backup directory.

`rollback` success results add top-level `rollback`, plus the normal `target`, `warnings`, and `hints`. `rollback.restored_from` contains `id`, `path`, `reason`, and `created_at` for the restored backup. `rollback.safety_backup` contains `id` and `path` for the safety backup created before restore. `rollback.target.path` identifies the restored workbook path.

Workbook-state-aware commands may return top-level `target`, `session`,
`coordination`, `recovery`, `warnings`, and `hints`. `target.kind` uses the fixed
vocabulary `source`, `file`, or `live_session`. `target` may also include `path`,
`description`, `note`, and command-specific fields such as `sheet`, `range`,
`form`, and `capture_state`. `session` may include `active`, `workbook_path`,
`workbook_name`, `dirty`, `save_required`, `live_newer_than_disk`,
`source_of_truth`, `discard_required`, `userforms_present`, `userform_count`,
and `mode`; `session status` also keeps `running`, `workbook_open`, and
`metadata` unchanged.

Top-level `status` and `session status` add `coordination`. A successful
observation always contains `busy` and `recovery_required`. Current owner fields
`resource_scope`, `operation_kind`, `command`, `pid`, and `started_at` appear
only when guarded OS-lock owner metadata is available. When
`recovery_required=true`, nested `recovery` includes public `reason`,
`operation`, `recorded_at`, optional `excel_pid`, and optional session ownership.
Busy and recovery state are independent and may both be true briefly. The
observation may change immediately and never authorizes a later operation.
Probe failure omits the field and adds `coordination_status_unavailable` without
changing session-status exit behavior. Top-level status represents a failed
recovery check with null `busy` / `recovery_required`,
`recovery_check_failed=true`, `session.dirty=null`,
`session.source_of_truth="uncertain"`, and `session.discard_required=true`.
Recovery metadata failures are not reported as idle. Warning and hint objects
contain `code` and `message`. `push`, `pull`,
`run`, `save`, `session`, `macros`, `inspect`, `export-image`, `form build`,
`form export-image`, and `edit` should use these fields to make workbook state
explicit without removing the existing compatibility fields under `workbook`.

### `recovery clear`

`xlflow recovery clear` is the configured workbook's explicit marker-clear
command. It acquires the normal workbook lease and performs a generation-checked
clear. When no marker exists, it succeeds idempotently with
`recovery.cleared=false`.

With a marker, normal clear succeeds only when `excel_pid` was recorded and the
operating system confirms that PID no longer exists. A live process, unknown
PID, unavailable process check, or malformed marker returns
`workbook_recovery_verification_failed` and preserves the marker.

`recovery clear --force` removes the current marker without process
verification. Human and JSON output must include a safety warning that the
command does not terminate VBA, close Excel, repair the workbook, or prove that
Excel-side mutation stopped. Success JSON adds:

```json
{
  "recovery": {
    "required": false,
    "cleared": true,
    "forced": true,
    "workbook": "C:\\projects\\sample\\sample.xlsm"
  },
  "warnings": [
    {
      "code": "recovery_force_cleared",
      "message": "The recovery marker was force-cleared. This did not terminate Excel or VBA and did not repair or verify workbook state."
    }
  ]
}
```

### `status`

`xlflow status` is a read-only project-level command that aggregates project, source, workbook, and session state. It does not modify workbook files, source files, or `.xlflow/state`.

`status` success results add top-level `project`, `session`, `state`,
`coordination`, `warnings`, and `hints`. The `command` envelope field is
`"status"`.

`project` contains:

- `root` — resolved project root directory.
- `workbook_path` — resolved configured workbook path.
- `src_paths` — array of resolved source directory paths (modules, classes, forms, workbook).
- `project_name` — configured project name from `xlflow.toml`.

`session` projects the same session observations as `session status`. On
Windows outside recovery, `session.running` reports whether xlflow reached an
Excel instance through the session record. `session.workbook_open` reports
whether the configured workbook was found in that instance. Both must be
true for `session.active` to be true. A reachable instance can have the
configured workbook closed. Both commands succeed when no session is active.
When a live session matches the configured workbook but its dirty state cannot
be inspected, `session.dirty` may be `null` rather than `false`. Outside
recovery, `session.save_required` remains the authoritative signal for unsaved
changes.

During recovery, status skips workbook COM access and reports
`session.workbook_open=null`, `session.dirty=null`,
`session.source_of_truth="uncertain"`, and `session.discard_required=true`.
The same uncertain session/state representation is used when recovery storage
cannot be read safely; status does not fall back to `dirty=false` or
`source_of_truth="saved_workbook"`.
Successful `session status` output uses `workbook.saved=false` for the read-only
operation. Its `session.dirty` and `session.source_of_truth` fields describe
the observed session state.

`state` contains:

- `src_newer_than_workbook` — true when any workbook-affecting source file (`.bas`, `.cls`, `.frm`, `.frx`, plus sidecar code) has an mtime newer than the saved workbook mtime.
- `live_session_newer_than_disk` — reported by the session probe when a live session workbook differs from the saved file on disk.
- `workbook_saved` — outside recovery, false when an active session reports
  `save_required=true` and true otherwise. This field describes the live
  session's save state. `workbook_last_modified_at` records the saved file's
  timestamp separately. During recovery or when recovery storage
  cannot be read safely, `workbook_saved` is `null` because the live save state
  is unknown.
- `source_of_truth` — `"saved_workbook"`, `"live_workbook"`, `"unknown"`, or
  `"uncertain"` while recovery is required.
- `workbook_last_modified_at` — ISO 8601 mtime of the saved workbook file (omitted when the file is missing).
- `latest_source_modified_at` — ISO 8601 mtime of the most recent workbook-affecting source file (omitted when no source files exist).
- `push_state_last_modified_at` — ISO 8601 mtime of `.xlflow/state/push.json` (omitted when the file does not exist).

`warnings` and `hints` are arrays of objects with `code` and `message`. Warning and hint codes include:

- `session_dirty` / `save_session` — live session has unsaved changes; `xlflow save --session` is recommended.
- `source_newer_than_workbook` / `push_source` — source files are newer than the saved workbook; `xlflow push` is recommended.
- `live_session_newer_than_disk` / `save_before_push` — live session workbook is newer than the saved file on disk.

Source freshness (`src_newer_than_workbook`) is a heuristic based on file modification times. Clock skew, manual file copies, and filesystem timestamp granularity can cause false positives or negatives. Consumers should treat this as an indication, not a strict synchronisation guarantee.

### `process list`

`xlflow process list` enumerates all local Excel processes regardless of whether they were started by xlflow. The command is workbook- and configuration-independent.

Success results add top-level `process` as an array of process objects. Each object contains:

- `pid` — integer process ID.
- `has_workbook` — boolean (`true` when at least one open workbook is confirmed, `false` when no workbook is confirmed, `null` when workbook state could not be determined).
- `recovery_required` — true when a recovery marker identifies this PID as an
  affected Excel process.
- `workbook_probe_skipped` — true when xlflow deliberately avoided the COM
  workbook probe because recovery is required.

When no Excel processes are running, `process` is an empty array and the command still succeeds.
For a PID referenced by recovery metadata, process list does not use COM to
probe its workbooks; `has_workbook` is null so observation cannot re-enter the
uncertain Excel instance.

### `process cleanup`

`xlflow process cleanup` terminates Excel processes in one of three modes:

- `<pid>` — graceful shutdown of a single process (falling back to force-stop if the process persists).
- `--auto` — graceful shutdown of only those Excel processes that have no open workbooks.
- `--all` — force-stop of ALL Excel processes regardless of workbook state.

`cleanup --all` always prompts for interactive confirmation unless `--yes` is passed. When `--json` is set with `cleanup --all`, `--yes` is required; otherwise a configuration error is returned. Confirming cancellation returns `process_cancelled` (exit code 0).

`cleanup` success results add top-level `process` as an object with:

- `action` — `"cleanup"`.
- `mode` — `"pid"`, `"auto"`, or `"all"`.
- `total` — number of targeted processes.
- `results` — array of per-process objects, each containing `pid`, `terminated` (boolean), and `method` (`"graceful"`, `"force"`, `"none"`, or `"unknown"` when the process exited but the shutdown method could not be determined).

Cleanup also evaluates recovery markers:

- `<pid>` clears only markers whose `excel_pid` matches a result with
  `terminated=true`.
- `--auto` clears only known matching PIDs that it actually terminated.
- `--all` may clear markers with no recorded PID only after cleanup succeeds and
  a new enumeration confirms that no Excel process remains.

Candidate workbook leases are acquired in stable identity order before cleanup,
and each clear rechecks marker generation. Partial termination failures preserve
the corresponding marker. Cleanup results add `recovery.cleared[]` and
`recovery.count` when one or more markers were removed.

`process cleanup` may return these error codes:

- `process_args_invalid` (exit code 2): invalid argument combinations.
- `process_not_found` (exit code 2): the requested PID does not correspond to an Excel process.
- `process_cancelled` (exit code 0): the user declined the `--all` confirmation prompt. This error code is set by the CLI layer and is never produced by the bridge; its mapping does not belong in `exitCodeForScriptResult`.
- `process_enumeration_failed` (exit code 3): process enumeration failed at the system level.
- `process_termination_failed` (exit code 3): one or more targeted processes could not be terminated.
- `process_cleanup_failed` (exit code 3): an unexpected error occurred during process cleanup.
- `wsl_args_invalid` (exit code 2): invalid opt-in environment or arguments.
- `wsl_environment_unsupported` (exit code 3): opt-in requires WSL; use native Windows directly.
- `wsl_interop_unavailable` (exit code 3): enable WSL interop or disable delegation.
- `environment` (exit code 3): local Excel command on Linux/macOS; opt in from WSL when available.
- `windows_xlflow_not_found` (exit code 3): WSL could not resolve the Windows `xlflow.exe`.
- `wsl_project_path_unsupported` (exit code 3): a delegated project or absolute path is not under `/mnt/<drive>`.
- `wsl_path_translation_failed` (exit code 3): `wslpath` could not translate a required path.
- `windows_xlflow_execution_failed` (exit code 3): WSL could not start Windows xlflow or could not decode delegated doctor output.

## Exit Codes

- `0`: success
- `1`: user-code or validation failure, including error-severity, unknown, or empty-severity lint/analyze findings (including source diagnostics reported by `check`), metrics threshold findings (`metrics_threshold_exceeded`), hotspot score-threshold findings (`metrics_hotspot_threshold_exceeded`), GUI boundary preflight failures, macro failure, macro timeout, VBE compile failure, missing macro target, removed-helper findings, missing UI sheets or buttons, VBA test failure, no tests found, missing or ambiguous filter targets, active workbook mismatches, duplicate test names within one module, invalid exported ranges, existing output files, unsupported export-image formats, unsupported form export-image formats, missing UserForms, `form_already_exists`, `unsupported_form_control`, `designer_write_failed`, capture window lookup failures, image capture failures, `edit` session requirements, invalid workbook edit selectors, invalid edit colors, `invalid_sheet_name`, `sheet_exists`, `fmt_check_failed` (unformatted files in `--check` mode), and workbook event-handler failures returned by the bridge
- `2`: CLI argument or configuration error, including invalid `push`, `run`, `session`, `save`, `runner`, `export-image`, `form new`, `form build`, `form export-image`, `module new`, `edit`, and `process` option combinations, invalid `fmt` mode combinations, invalid metrics thresholds or exclusion patterns, plus `process_args_invalid` and `process_not_found` errors from the bridge
- `3`: environment or operational failure, including workbook lock contention
  (`workbook_busy`, `workbook_busy_timeout`, `workbook_busy_cancelled`),
  workbook recovery (`workbook_recovery_required`,
  `workbook_recovery_verification_failed`,
  `workbook_recovery_publication_failed`,
  `coordination_recovery_check_failed`), Excel, COM, VBIDE, PowerShell, script
  execution failures, WSL delegation failures, and process
  enumeration/termination errors (`process_enumeration_failed`,
  `process_termination_failed`, `process_cleanup_failed`)

For `fix`, `fix_args_invalid` and standard project `config_error` failures use
exit `2`; `source_encoding_invalid`, `fix_source_changed`, and
`fix_edits_invalid` use exit `1`; `fix_failed`, `fix_cancelled`,
`fix_rollback_failed`, and `fix_cleanup_failed` use exit `3`. Rollback failure
supersedes a triggering stale-state or cancellation error. Post-commit cleanup
failure explicitly reports `committed=true` in error details.

`diff` intentionally returns `0` when differences are found. Consumers should inspect `diff.summary.total_diffs` to distinguish changed and unchanged inputs.

## VBA Test Rules

New and initialized projects include `src/modules/Xlflow/XlflowAssert.bas`. The helper keeps `AssertEquals expected, actual, [message]` backward-compatible as non-strict scalar equality, and adds strict scalar equality, `Null` / `Empty` assertions, numeric tolerance assertions, binary string assertions, regex matching, one- and two-dimensional array equality, `Range.Value2` equality, and object reference identity assertions. Assertion failures use the xlflow assertion error number (`vbObjectError + 513`), a stable `Err.Source` of `XlflowAssert.<AssertionName>`, and formatted values such as `<Long: 1>`, `<String: "1">`, `<Empty>`, `<Null>`, and `<Nothing>`.

Use `AssertStrictEquals` when `VarType` must match. Use `AssertRangeEquals` for Excel range values instead of passing a `Range` object to `AssertEquals`. `AssertRangeEquals` compares values only; formulas, number formats, styles, merged-cell state, row heights, and column widths are out of scope. String contains / starts-with / ends-with assertions use binary comparison. `AssertMatches` uses late-bound `VBScript.RegExp` with `IgnoreCase = False` and no multiline mode.

Example:

```vb
Public Sub TestCreateReport()
    AssertEquals 10, Sheets("Result").Range("A1").Value
    AssertStrictEquals CDbl(10), Sheets("Result").Range("A1").Value2
    AssertRangeEquals 10, Sheets("Result").Range("A1")
End Sub
```

## Lint Rules

The canonical static-analysis registry owns rule identity, defaults, severity,
configuration binding, inline-suppression eligibility, preflight behavior, and
real-time eligibility for the lint and analyzer rules described below. The
generated diagnostic catalog and `xlflow rules --json` are projections of that
registry; this section defines command behavior and compatibility.

### Procedure terminator compatibility evidence

`VB010`, `VB011`, `VB012`, and the procedure-boundary cases of `VB014` describe
source structure around procedure boundaries, but their evidence layers are not
interchangeable. In particular,
tree-sitter structure or the boundary tracker is an xlflow parser observation;
it is not, by itself, proof that Excel's VBE rejects the source. The local VBE
oracle is authoritative for compile acceptance, while xlflow may retain a
separate style or maintainability preference for an accepted form.

The procedure-terminator audit for issue #597 uses one isolated oracle fixture
for each opener/terminator pair in the following matrix, repeated for standard,
class, ThisWorkbook, and worksheet modules (60 fixtures in total):

| Opener         | Terminators under test                    |
| -------------- | ----------------------------------------- |
| `Sub`          | `End Sub`, `End Function`, `End Property` |
| `Function`     | `End Sub`, `End Function`, `End Property` |
| `Property Get` | `End Sub`, `End Function`, `End Property` |
| `Property Let` | `End Sub`, `End Function`, `End Property` |
| `Property Set` | `End Sub`, `End Function`, `End Property` |

Each fixture contains exactly one procedure boundary and records three
independent results:

- parser/CST and boundary-tracker interpretation;
- observed VBE Compile acceptance or rejection, with Excel version/build,
  bitness, locale, and cleanup provenance; and
- the xlflow diagnostic policy, including severity and source-preflight
  blocking.

The promoted issue #597 run used Excel 16.0, build 17932, x64, `ja-JP`, and
covered all 60 fixtures sequentially after the known accept/reject controls.
The result was consistent for standard modules, class modules, `ThisWorkbook`,
and worksheet document modules:

| Opener         | `End Sub`                              | `End Function`                         | `End Property`                   |
| -------------- | -------------------------------------- | -------------------------------------- | -------------------------------- |
| `Sub`          | accepted baseline                      | rejected: `VB012` error/blocking       | rejected: `VB012` error/blocking |
| `Function`     | rejected: `VB012` error/blocking       | accepted baseline                      | rejected: `VB012` error/blocking |
| `Property Get` | accepted by VBE: `VB066` style warning | accepted by VBE: `VB066` style warning | accepted baseline                |
| `Property Let` | rejected: `VB012` error/blocking       | rejected: `VB012` error/blocking       | accepted baseline                |
| `Property Set` | rejected: `VB012` error/blocking       | rejected: `VB012` error/blocking       | accepted baseline                |

`VB012` therefore remains a correctness, compile-equivalent, unsuppressible
`error` and source-preflight blocker only for the rejected combinations. `VB066`
(`Procedure terminator style mismatch`) represents the accepted `Property Get`
forms. It is a default-enabled, high-precision, file-local `warning` on `lint`
and LSP, is inline-suppressible, and is never compile-equivalent or
preflight-blocking. The accepted fixtures forbid `VB012` on both public
surfaces, so a parser/CST mismatch cannot block `push` or `run` merely because
the source uses a noncanonical closer. The focused regression contract also
ensures that the confirmed accepted forms do not retain a duplicate `VB014`
recovery blocker.

The `lint` and LSP projections must use the same classification. A VBE-accepted
terminator form must not block `push`, `run`, or another source-preflight gate
because of `VB012`; parser-recovery findings remain a separate contract and
must be tested explicitly for the same accepted fixture.

Lint issue objects contain `code`, `severity`, `file`, `line`, `message`, and may include `column`, `kind`, `symbol`, and `suggestion`. `column` is 1-based when available and omitted for legacy line-only findings. `VB014` recovery findings additionally use `kind="parser_recovery"` and may include `parser_node` (`"ERROR"` or `"MISSING"`), `parser_token` (short normalized recovery text), and `context` (a short source-line excerpt). `VB021` may use the same optional `context` field on one representative declaration of an unreachable private call cluster; the value lists the cluster's qualified procedure names while each declaration retains its own issue location. When xlflow can confidently identify an unclosed block, VB014 also includes `block_kind`, `expected_closer`, `opening_line`, and `opening_column`; its primary location is the point where the closer is expected, while the metadata identifies the unmatched opener. Human lint output renders available positions as `file:line:column` and includes VB014 recovery detail.

Analyzer finding objects use the same core location and remediation fields. Their public severity is `error`, `warning`, or `information`; human output preserves all three values, JSON uses the lowercase string, and LSP projects `information` as `DiagnosticSeverity.Information`. `VBA214` additionally includes `scope_end_line`: `line` identifies the `On Error Resume Next` start, and `scope_end_line` identifies the path-specific restoration or exit boundary.

Core declaration, member-access, error-handling, Excel object, and procedure-scope rules use `tree-sitter-vba` so comments, string literals, procedure scope, and individual declarators are handled structurally.

- `VB001`: missing `Option Explicit`
- `VB002`: `Select` usage
- `VB003`: `Activate` usage
- `VB004`: broad `On Error Resume Next` usage. The lint rule evaluates
  statement-level recovery within the enclosing procedure, including
  colon-separated statements on one physical line. A bounded probe that
  restores normal handling with `On Error GoTo 0`, or replaces it with an
  explicit `On Error GoTo <label>` handler, is not reported; a procedure exit
  without either restoration remains a finding.
- `VB005`: possible implicit `Variant`; VBA identifier type characters `$`, `%`,
  `&`, `!`, `#`, `@`, and `^` count as explicit `String`, `Integer`, `Long`,
  `Single`, `Double`, `Currency`, and `LongLong` types respectively
- `VB006`: module-level `Public` variable usage
- `VB007`: automation-hostile GUI boundaries such as file pickers, modal dialogs, UserForms, message pumps, or external process launches. Direct `MsgBox` and `InputBox` usage remains in scope for this rule; `XlflowUI.MsgBox` and `XlflowUI.InputBox` are the approved dialog wrappers for runtime-aware automation. JSON findings may include `kind`, `symbol`, and `suggestion`.
- `VB008`: typographic quote characters that can trigger VBE compile dialogs
- `VB009`: likely C-style quote escapes that leave a VBA string literal
  unterminated. A literal backslash adjacent to doubled VBA quote characters is
  not reported when the physical line's string literals are closed.
- `VB010`: unterminated `Sub`, `Function`, or `Property` procedure. Procedure
  boundary validation follows mutually exclusive `#If`/`#ElseIf`/`#Else`
  compilation branches, so a declaration selected in one branch may share its
  matching `End` statement after `#End If` without producing a false
  unterminated-procedure finding. `Function`, `Sub`, or `Property` words inside
  `Enum`/`Type` declarations are not procedure starts when they have a valid
  member name; reserved-keyword members remain invalid VBA and are not silently
  accepted by this rule.
- `VB011`: unexpected `End Sub`, `End Function`, or `End Property`
- `VB012`: mismatched procedure end statement
- `VB028`: bare `MsgBox` or `InputBox` calls are present while `XlflowUI.bas` is in the source tree. These calls can bind to `XlflowUI.MsgBox` / `XlflowUI.InputBox` instead of the VBA built-ins and fail at compile time. Use `XlflowUI` wrappers for xlflow-managed dialogs, or explicitly call `VBA.Interaction.MsgBox` / `VBA.Interaction.InputBox` for intentional native dialogs.
- `VB013`: missing whitespace before a line-continuation underscore
- `VB014`: `tree-sitter-vba` parser recovery found an `ERROR` or `MISSING` node, or xlflow's conservative source-structure gate found an unmatched block that the accepting CST intentionally represents as fragments. It is a fail-closed parser-compatibility diagnostic for `push` and `run`, not by itself a claim that Excel/VBA rejects the source. A second `Dim` or `ReDim` keyword after a declaration comma is reported here, and its recovered fragments do not create `VB005`, `VB019`, or `VB020` declaration findings. When the block matcher can identify an unmatched multiline `If`, `For`, `Do`, `While`, `With`, or `Select Case` opener, it reports the expected closer and opening location. If a parent closer is exactly aligned with its outer opener and every skipped nested opener is indented further, that parent closer is the primary location for the nested missing closer. Conditional-compilation-split multiline `If` headers are balanced across every possible branch so the flat `if_statement`, `elseif_fragment`, `else_fragment`, and `end_if_fragment` CST remains lint-compatible; other ambiguous structures retain generic recovery guidance. Consumers should use available recovery and block metadata to investigate and should not rewrite otherwise-valid VBA solely to satisfy parser compatibility.
- `VB015`: a VBA logical line uses more than 24 line-continuation characters; the diagnostic identifies procedure declarations and calls when that source shape is unambiguous
- `VB018`: local declarations or parameters shadow module-level names, procedure names, or same-scope declarations
- `VB019`: mixed multiple declarators where only some names have explicit `As <Type>`;
  identifier type characters are explicit types and do not count as implicit
  `Variant` declarators
- `VB020`: unused procedure-local variable or constant; VBA type-declaration characters
  (`$`, `%`, `&`, `!`, `#`, `@`, `^`) are normalized as part of the identifier
  identity when matching declarations to references
- `VB021`: private procedure unreachable from known project roots; confirmed call edges, host events, tests, externally callable public standard-module APIs as possible roots, and conservative dynamic callback possibilities are considered
- `VB022`: legal but confusing parenthesized call syntax such as `Foo (bar)`;
  it remains a maintainability warning and does not claim that VBE rejects the
  source
- `VB023`: `For Each` control variable is undeclared or obviously incompatible;
  declaration resolution uses Procedure IR for procedure and module scopes, and
  unresolved composite control targets such as array elements remain fail-open.
  Iterable-source validation complements this control-variable check using the
  shared array/collection shape facts; known dynamic arrays are accepted, while
  unknown, external, and unresolved Variant sources remain fail-open
- `VB026`: `Resume` is used outside a likely error-handler context
- `VB027`: nested `With` blocks use implicit Excel members whose target can be ambiguous
- `VB029`: `Option Explicit` is present and an assignment target or loop control variable is not declared in the project-visible namespace
  The `VB029` diagnostic reports against the current source file, but its declaration lookup includes public module-level variables, constants, user-defined types, and enums from project standard modules. Class module names with `Attribute VB_PredeclaredId = True` also resolve as default-instance assignment targets, including `Set ClassName = Nothing`; classes with a false or omitted attribute do not acquire this project-visible value binding. The declared module name, rather than the source filename, identifies the instance. LSP requests use the coherent workspace symbol snapshot, including unsaved class attribute edits, for this lookup.
- `VB030`: procedure call argument has an inferred, array/object, or otherwise
  uncertain mismatch with the resolved signature; it remains a warning
- `VB045`: deterministic argument-count, duplicate-name, unknown-name, or
  named/positional binding error rejected by the VBE; it is an error and blocks
  source preflight. Standalone `xlflow lint` uses the shared argument checker
  and reports VB045 in `issues` with a one-based range, returning
  `lint_failed` (exit 1) for confirmed errors. It uses the same project
  reference selection as other lint checks and requires no generated manifest
  for portable signatures. Calls in additional lint-only test modules see
  both configured sources and other visible test declarations. Test-only
  declarations do not shadow calls in configured production sources.
  Binding uses visible local/project declarations before
  built-in signatures and fails closed for ambiguous or conditionally compiled
  call signatures. For an unqualified call, a callable declaration in the
  current module wins over a same-named Public procedure in another standard
  module; the latter is used only when no current-module callable exists.
  For direct method calls on explicitly typed locals and parameters, the
  argument checker also verifies required positions skipped by named arguments
  or empty slots. A standalone bare member statement can omit a required
  argument too. These checks require a matching procedure IR call and method
  signature. They exclude dynamic receivers, conditional declarations,
  properties and implicit default members. Missing parameter metadata does
  not prove that a method accepts zero arguments.
  Qualified calls retain their explicit receiver. The batch analyzer may
  project the same compile-equivalent diagnostic on its `analyze` surface.
- `VB046`: duplicate declaration rejected by the VBE. Declaration names are
  compared case-insensitively within one module, procedure, Enum, or user-defined
  Type scope. Procedure parameters, local/Static variables, and local constants
  share one procedure scope; module declarations share one module scope. Enum
  members and Type fields are compared only within their containing declaration.
  Repeated `Option Explicit`, `Option Base`, `Option Compare`, and `Option Private
Module` directives are also reported as duplicate same-kind declarations.
  Property Get/Let/Set accessor groups are allowed when they form a valid
  accessor set; a repeated accessor or a collision between a Property and a
  non-Property procedure is reported. Mutually exclusive conditional-compilation
  branches are not compared when branch exclusivity can be proven. The later
  declaration is the primary issue range, and the finding is an unsuppressible
  error that blocks source preflight.
- `VB047`: declaration appears in a source position rejected by the VBE. An
  `Option` statement after another declaration (an `Implements` clause is
  permitted before options in class modules), a module declaration after the
  first procedure declaration, or a module-only declaration nested inside a
  procedure is reported. Procedure-local `Dim`, `Static`, and local `Const`
  declarations remain valid. The declaration header is the primary issue range;
  uncertain parser-recovery or conditional-branch ordering is fail-open, and the
  finding is an unsuppressible error that blocks source preflight.
- `VB048`: a procedure parameter declaration violates a VBA compile-time
  contract, such as an invalid array shape, `ParamArray` placement or type,
  required parameters after `Optional`, an unsupported UDT passing mode, an
  excessive parameter count, or a definitely invalid optional default value.
  Structural violations remain reportable when type resolution is incomplete;
  type-dependent compatibility checks are fail-open for unknown or ambiguous
  types. The parameter (or procedure name for a parameter-count violation) is
  the primary issue range, and the finding is an unsuppressible error that
  blocks source preflight.
- `VB049`: Property Get/Let/Set accessors with the same module-local name do
  not form a compatible VBA accessor contract. The check validates setter value
  parameters and return declarations, indexed-parameter shape/order and
  passing metadata, and Get return type versus the setter value type. Let and
  Set value types are checked against the VBE's value/object compatibility
  rules when the type is resolved; unknown or ambiguous types are fail-open.
  Cross-accessor findings point at the later inconsistent accessor and are
  unsuppressible errors that block source preflight.
- `VB050`: a declaration uses a module context that VBA rejects. `Event`,
  `Implements`, `Friend`, and `WithEvents` are checked against the canonical
  standard/class/document/UserForm kind. Object modules additionally reject
  public `Const`, fixed-length `String`, arrays, `Type`, and non-`Private`
  `Declare` members. `WithEvents` must be a module-level, scalar, explicitly
  event-capable object without `As New`; unresolved or ambiguous type metadata
  remains fail-open. The issue `kind` identifies the specific contract (for
  example `invalid_event_module` or `invalid_withevents_shape`), and the
  declaration keyword/declarator is the primary range. This is a
  compile-equivalent, unsuppressible error that blocks source preflight.
- `VB051`: the `Me` token occurs in a standard module. Only an AST `Me` token
  is considered; comments, strings, attributes, and other `Me`-related forms
  are ignored. The token is the primary range and the finding is an
  unsuppressible compile-equivalent error that blocks source preflight.
- `VB052`: a call resolves to a project-local target that is provably missing
  or known to be non-callable (for example, a scalar, `Const`, `Type`, Enum
  member, or Event). Bare names that could be external, late-bound, dynamic,
  or otherwise incomplete remain quiet. The canonical procedure resolver is
  shared by lint, analyze, LSP, Call Hierarchy, impact, and effect analysis;
  only a complete, certain project-local outcome is diagnosed.
- `VB053`: a bare Enum member has multiple visible project candidates with no
  lexical winner. TypeLib metadata is an external fallback, so duplicate
  records for one globally exposed constant do not establish ambiguity.
  Qualified members, unique candidates, incomplete TypeLib/project snapshots,
  and unresolved conditional branches remain quiet. The member identifier is
  the primary range.
- `VB054`: `RaiseEvent` names an event that is not declared in the same object
  module. Only a complete object-module event set is considered; external or
  incomplete references remain quiet, and the event identifier is the primary
  range.
- `VB059`: compile-equivalent call syntax error. It reports explicit `Call`
  statements whose arguments are not parenthesized, empty or multi-argument
  parentheses on standalone calls, Function calls used in expressions without
  required parentheses, and explicit `Call` targets that the AST identifies as
  invalid. Valid ByRef/ByVal parenthesized argument idioms such as
  `WritePair (first), (second)` remain quiet. The rule is an unsuppressible
  error and blocks source preflight; parser recovery alone is not sufficient
  evidence.
- `VB060`: an assignment targets a `Const` value rejected by the VBE; it is an
  unsuppressible error and blocks source preflight. The target must be a
  provably resolved constant declaration or a complete qualified constant
  reference. A member access whose receiver is omitted or unresolved is not
  enough evidence, because the final member name may be a writable property
  (for example, `Range.Hidden`).
- `VB061`: a fixed array declaration has a constant lower bound greater than
  its upper bound; it is an unsuppressible error and blocks source preflight.
- `VB062`: a conditional branch statement uses a form that VBA rejects. The
  finding is an unsuppressible compile-equivalent error and blocks source
  preflight; ambiguous parser recovery remains `VB014`.
- `VB063`: a `Select Case` branch is outside a `Select Case` block, duplicates
  `Case Else`, or follows `Case Else`. The finding is an unsuppressible
  compile-equivalent error and blocks source preflight; malformed/recovered
  constructs remain `VB014`.
- `VB064`: an `Open` statement contains a provably malformed file-mode shape,
  such as a missing mode after `For`. The finding is an unsuppressible
  compile-equivalent error and blocks source preflight; ambiguous recovery
  remains `VB014`.
- `VB065`: a `TypeOf` expression has a provably malformed syntax shape. The
  finding is an unsuppressible compile-equivalent error and blocks source
  preflight; ambiguous recovery remains `VB014`.
- `VB066`: a `Property Get` uses `End Sub` or `End Function`. Excel's VBE
  accepts these forms, but `End Property` remains xlflow's canonical style.
  The finding is a default-enabled, high-precision, file-local warning on
  `lint` and LSP, supports inline suppression, and never blocks source
  preflight. This style preference is intentionally separate from `VB012`,
  which is reserved for VBE-rejected terminator combinations.
- `VB031`: standard `.bas` module is missing `Attribute VB_Name`
- `VB032`: repeated `?` Debug.Print shorthand such as `?? "hoge"`
- `VB033`: member is not present on the resolved receiver type
- `VB034`: assignment targets a read-only property
- `VB035`: expression reads a write-only property
- `VB036`: object assignment omits `Set`
- `VB037`: value assignment incorrectly uses `Set`; the VBE rejects it, so it
  is an error and blocks source preflight
- `VB038`: assigned expression is incompatible with the resolved target type
- `VB039`: method without a return value is used as an expression
- `VB040`: documentation comment references an unknown procedure parameter
- `VB041`: documentation comment lists duplicate or case-only duplicate parameters
- `VB042`: documentation comment has `Returns:` on a `Sub`
- `VB043`: documentation comment is not associated with any declaration
- `VB044`: an enabled local procedure-name string constant does not exactly match its enclosing procedure name. The constant name comparison is case-insensitive; only direct string literals are checked.

Projects that intentionally use interactive GUI entrypoints may set `[lint].disabled_rules = ["VB007"]` to suppress `VB007`. This changes lint behavior only; `run --headless` still rejects GUI boundaries during preflight.

Compile-dialog prevention findings `VB008` through `VB015`, `VB028`, `VB029`, `VB031`, `VB032`, `VB037`, and `VB045` through `VB065` are always enabled and block source preflight before `push` or `run` opens Excel. These diagnostics are not inline-suppressible. `VB066` is deliberately outside this safety range: it is a suppressible style warning for VBE-accepted `Property Get` terminators and never blocks preflight.

`[preflight].allowed_diagnostics` is an empty-by-default project policy for the
shared source-preflight gate used by `push`, configured-workbook `run`,
`run --push`, `init`, module installation, and sidecar form writes. Entries are
trimmed, uppercased, deduplicated in first-occurrence order, and must be
canonical registry IDs with `preflight_blocking = true`. Empty entries are
ignored. Unknown IDs, non-blocking registry IDs, and non-registry codes are
configuration errors; wildcards are unsupported. The registry field and
`xlflow rules` continue to describe default behavior.

A listed diagnostic remains enabled at its original severity on each supported
`lint`, `analyze`, or LSP surface and remains subject to the existing
inline-suppression contract. `lint` and `analyze` retain their normal CLI exit
behavior; LSP publishes diagnostics and does not participate in the CLI
exit-status contract. Only the workbook source-preflight decision changes.
Applied waivers are deduplicated by diagnostic location within one CLI app,
aggregated deterministically by code, and emitted through the existing
`warnings` envelope as
`preflight_diagnostic_allowed` with `rule`, `count`, and a warning that VBE
compilation may still fail. Warnings remain attached when another diagnostic
blocks preflight or a later Excel/VBE step fails. Caller-specific ignored
analysis codes are removed before policy classification and do not produce a
waiver warning.

Parser or analyzer execution failures, unreadable source, duplicate VBA
components, and UserForm artifact/integrity errors such as `FRM...` and
`UFY...` are outside the registry policy and cannot be waived.

Projects should disable configurable lint rules with `[lint].disabled_rules` using stable diagnostic IDs, for example `disabled_rules = ["VB002", "VB006"]`. Legacy per-rule booleans remain accepted for compatibility, but emit deprecation warnings. If a legacy boolean enables a rule that is also listed in `disabled_rules`, `disabled_rules` takes precedence and xlflow emits a conflict warning.

`[lint].disabled_rules` lookup is case-insensitive, preserves deterministic
duplicate removal, and rejects unknown or non-configurable IDs. Its precedence
over legacy booleans and `[lint.procedure_name_constant]` remains unchanged.

Source files may also suppress specific line-bound diagnostics locally with apostrophe comments. `xlflow:disable-next-line <ID...>` suppresses the listed IDs on the following source line, and `xlflow:disable-line <ID...>` suppresses the listed IDs on the same source line. IDs are the same stable codes shown in CLI output, for example `VB002` or `VBA205`, and multiple IDs are separated by whitespace. Inline suppression only hides matching IDs at the annotated line; unrelated diagnostics on that line are still emitted.

Preflight-blocking diagnostics cannot be suppressed inline: `VB008` through `VB015`, `VB028`, `VB029`, `VB031`, `VB032`, `VB037`, `VB045` through `VB065`, and analyzer errors such as `VBA104`, `VBA105`, `VBA106`, `VBA211`, `VBA228`, and `VBA229` must remain visible before `push` or `run` opens Excel. `VB066` is not in this list because it is an inline-suppressible, non-blocking style warning. Unsupported inline suppressions are reported in command `warnings` as `unsupported_inline_suppression_rule`.

`VBA249` is intentionally excluded from this preflight-blocking set. Its
`error` severity records a deterministic runtime failure, while its
`runtime-error` evidence class keeps the source-preflight decision
non-blocking and allows normal inline/configuration suppression.

`VBA250` is also non-blocking. It reports a warning when a `Worksheet.Select`
or `Range.Select` operation lacks a procedure-local proof that its required
workbook or worksheet is active, while the `runtime-safety` evidence class
keeps intentional UI navigation separate from compile-equivalent diagnostics.

Unknown inline suppression IDs are reported in command `warnings` as `unknown_inline_suppression_rule`. Known suppressions that do not suppress a diagnostic for the current command family are reported as `unused_inline_suppression`; `lint` evaluates `VB...` usage and `analyze` evaluates `VBA...` usage. Config-level `disabled_rules` remain global, while inline suppression is local to the annotated source line.

Configurable lint rule IDs map to legacy keys as follows: `VB001` = `require_option_explicit`, `VB002` = `forbid_select`, `VB003` = `forbid_activate`, `VB004` = `forbid_on_error_resume_next`, `VB005` = `detect_implicit_variant`, `VB006` = `forbid_public_module_fields`, `VB007` = `forbid_interactive_input`, `VB018` = `detect_scope_shadowing`, `VB019` = `detect_multiple_declarator_clarity`, `VB020` = `detect_unused_local_variables`, `VB021` = `detect_unused_private_procedures`, `VB022` = `detect_confusing_call_syntax`, `VB023` = `detect_for_each_control_type`, `VB026` = `detect_dangerous_resume`, and `VB027` = `detect_nested_with_ambiguity`. `VB044` uses `[lint.procedure_name_constant]` instead of a legacy boolean; it is disabled by default, requires `constant_name` when enabled, and may be disabled through `[lint].disabled_rules`.

Higher-signal lint rules `VB019`, `VB020`, `VB022`, `VB023`, and `VB026` are enabled by default. Heavier project-wide lint rules `VB018`, `VB021`, and `VB027` are disabled by default and can still be enabled with their legacy `[lint]` booleans during the compatibility window.

Optional maintainability rules `VB067`-`VB092` are disabled by default and
available in `lint` and LSP. Their independent `[lint]` keys, syntax boundaries,
and VBE evidence are specified in [VBA maintainability diagnostics](vba-maintainability-diagnostics.md).
`detect_redundant_step_one` and `require_explicit_step` cannot both be true.

## Analysis Rules

- `VBA101`: object variable assignment likely missing `Set`
- `VBA102`: object-returning function assignment likely missing `Set`
- `VBA103`: object-returning function body likely missing `Set <FunctionName> = ...`
- `VBA104`: known Excel object/member mismatch such as `Worksheet.DisplayGridlines`
- `VBA105`: removed `XlflowLog` trace helper call
- `VBA106`: removed `XlflowSetTraceFile` trace helper call
- `VBA201`: a result assigned from `Excel.Range.Find` is dereferenced before a `Nothing` check when the `.Find` receiver resolves as `Excel.Range`; project-defined or unresolved `.Find` receivers are excluded
- `VBA202`: object variable may be dereferenced before a definitely non-`Nothing` value is proven on every reachable path
- `VBA203`: a change to `Application.ScreenUpdating`, `Application.EnableEvents`, `Application.DisplayAlerts`, `Application.Calculation`, `Application.StatusBar`, `Application.Cursor`, `Application.Interactive`, `Application.AskToUpdateLinks`, `Application.AutomationSecurity`, or `Application.CutCopyMode` cannot be proven restored to its previous value on every exit; the reason may identify a restore-like assignment without treating it as an all-exit proof
- `VBA204`: normal execution can fall through into an error-handler label
- `VBA205`: ambiguous Excel workbook or worksheet scope: active UI objects, unqualified worksheet members (`Range`, `Cells`, `Rows`, and `Columns`), unqualified sheet collections, positional workbook/window access, uncaptured `Workbooks.Open`, or `ThisWorkbook` in an add-in standard module
- `VBA206`: runtime-safety warning for temporary, parenthesized, property/member, or indirect ByRef argument forms; it remains configurable and inline-suppressible
- `VBA228`: definite ByRef type or array-shape mismatch rejected by the VBE; the VBE-accepted low-level reinterpretation of a project-local user-defined-type array, including a workspace-resolved type, as a pointer-sized intrinsic array is excluded structurally, without library-specific type-name exceptions. When workspace indexing is incomplete, defer a mismatch that depends on unresolved type information. It is an unsuppressible error and blocks source preflight, and remains enabled even when `VBA206` is disabled.
- `VBA207`: `Dictionary` or `Collection` access without an obvious existence guard; definite absence is a warning and unknown existence is information
- `VBA208`: `ReDim Preserve` is used on a multi-dimensional array
- `VBA209`: object or array comparison mistake
- `VBA210`: a `Function` or `Property Get` may reach normal exit without a valid return assignment on every reachable path
- `VBA211`: expanded known Excel object/member mismatch
- `VBA212`: a `Nothing`/`IsArray` guard and matching nested member, object/index, bound, or resolved side-effecting getter access share an eagerly evaluated `And`, `Or`, `IIf`, `Choose`, or `Switch` expression
- `VBA213`: direct `Scripting.Dictionary` iteration is used as if it yielded values or objects
- `VBA214`: `On Error Resume Next` remains active across an unsafe scope; it is a warning even for resolved project-local calls
- `VBA215`: a resolved `Range.Find` or `Range.Replace` call omits Excel settings that can inherit saved UI or macro state
- `VBA216`: a range expression provably mixes explicit worksheet roots
- `VBA217`: a last-row calculation depends on an implicit worksheet root or unstable boundary pattern
- `VBA218`: a resolved Excel API call can raise a runtime error or return `Variant/Error` when no result exists, but its documented failure contract is not handled
- `VBA219`: an explicitly acquired local Workbook or VBA file handle cannot be proven closed on every exit; the reason may identify a matching Close recognized on only some paths
- `VBA220`: a supported event handler can re-enter itself or trigger a related event chain; unresolved calls are reported as uncertainty
- `VBA221`: a direct project-local call can leave an `Application` property changed because cleanup is not proven on every exit; the reason may identify a restore-like callee assignment without treating it as an all-exit proof
- `VBA222`: a public API exposes an inaccessible, ambiguous, or unresolved type
- `VBA223`: a credential-like value appears directly in VBA source; structural matches are reported without exposing the value
- `VBA224`: conservative procedure-local analysis finds potentially untrusted data flowing into a sensitive API
- `VBA225`: repeated cell-by-cell Excel object-model work occurs inside a non-trivial loop; nested loops increase the warning's context but do not escalate it to error
- `VBA226`: a `Range.Value` / `Value2` result is consumed with an unsafe scalar, one-dimensional, dimension/order, bounds, or destination-shape assumption
- `VBA227`: an array lifecycle, allocation, dimension, bound, or object-array assignment assumption is not proven safe
- `VBA229`: a procedure-local `Dim` or `Static ... As <Type>` declaration uses a type name that cannot be resolved
- `VBA230`: Dictionary `.CompareMode` is changed after the same identity definitely received an entry
- `VBA231`: Dictionary `.Keys` or `.Items` is repeatedly materialized inside a loop
- `VBA232`: accesses derived from the same Dictionary key source use inconsistent explicit normalization
- `VBA233`: a late-bound Dictionary depends on an undefined Scripting comparison constant
- `VBA234`: a `For Each` loop mutates the same Collection identity it is enumerating
- `VBA235`: a zero-based index is used directly with a one-based Collection
- `VBA236`: a process-launch command may combine external input, an unquoted executable path, a command-line secret, or unobserved execution
- `VBA238`: a loop repeatedly resolves an invariant Excel object-model member chain that can be cached outside the loop
- `VBA239`: a SQL statement may combine external input, dynamic identifiers, locale-sensitive values, manual quoting, or wildcard input before execution
- `VBA241`: `ReDim Preserve` repeatedly resizes an array inside a reachable loop, causing repeated copies
- `VBA242`: an expensive operation targets an entire row, column, worksheet, or unbounded `UsedRange` where a bounded range is likely intended
- `VBA243`: a bulk or repeated `Range.Value` transfer may benefit from `Range.Value2` when Date/Currency coercion is not required
- `VBA244`: uniquely resolved project-local procedures form a recursive or cyclic dependency; normal analysis reports one deterministic representative witness per cyclic SCC, and dangerous reachable effects elevate severity
- `VBA245`: a destructive or state-dependent file operation receives an empty/root, relative/current-directory, wildcard, traversal, overwrite, same-source/destination, external-input, or uncleared temporary path
- `VBA246`: a recognized HTTP client exposes credentials, weakens TLS/certificate validation, logs authorization data, uses a sensitive module constant, or downloads and launches executable/script content
- `VBA247`: a recognized ServerXMLHTTP or WinHTTP request is sent without a proven finite timeout on every reaching path
- `VBA248`: a procedure call passes multiple positional `True`/`False` literals, or a single positional literal targets a uniquely resolved procedure with multiple optional Boolean switches
- `VBA249`: a constant, type, CFG, and dataflow fact proves that an expression will fail at runtime on every relevant reachable path
- `VBA250`: a `Worksheet.Select` or `Range.Select` operation lacks a procedure-local proof that its required active workbook or worksheet state is satisfied
- `VBA251`: a typed Excel `Match`, `VLookup`, or `HLookup` call omits its match-mode argument and relies on Excel's approximate-match default
- `VBA252`: a typed `Excel.WorksheetFunction` member is absent from the complete generated TypeLib member set
- `VBA253`: a known implicit, indexed, or recursive default-member access is used where the member can be made explicit
- `VBA254`: a default-member access is unbound, late-bound, or incomplete (opt-in)
- `VBA255`: bang notation (`receiver!name`) uses stringly typed/default-member semantics (opt-in)
- `VBA256`: procedure-local scalar assignment value is never observed before overwrite or exit
- `VBA260`: a `ThisWorkbook.Worksheets("name")` access uses a visible sheet name when an authoritative workbook catalog resolves a stable CodeName (opt-in, batch-only)
- `VBA261`: a generated-TypeLib worksheet-function member is dispatched through `Excel.Application` instead of the explicit `WorksheetFunction` object (opt-in)
- `VBA262`: a bare Excel host bracket expression such as `[A1]` hides its object-model binding (opt-in)
- `VBA265`: a private-procedure parameter is never referenced in the procedure body (opt-in)
- `VBA266`: a module-level `Private Const` is never referenced in the module (opt-in)
- `VBA267`: a `Private Type` member is never accessed through a resolvable member expression (opt-in)
- `VBA268`: a procedure-local scalar variable is read but never assigned (opt-in)
- `VBA269`: a procedure-local variable is read on a path where no assignment is guaranteed (opt-in)
- `VBA270`: a worksheet-visible `Function` in a standard module is named after a valid A1 or R1C1 cell reference (opt-in)
- `VBA271`: a `ParamArray` parameter is always zero-based despite `Option Base 1` (opt-in)
- `VBA272`: a qualified `VBA.Array(...)` call returns a zero-based array despite `Option Base 1`; unqualified `Array(...)` honors `Option Base` (opt-in)
- `VBA273`: an ordinary parameter implicitly defaults to `ByRef` (opt-in)
- `VBA274`: a parameter with effective `ByVal` semantics is reassigned (opt-in)
- `VBA275`: a `ByRef` parameter is provably never used to replace the caller's argument and can be `ByVal` (opt-in)
- `VBA276`: a Property Let/Set final value parameter explicitly says `ByRef` although VBA passes it `ByVal` (default-on)
- `VBA277`: explicit `ByRef` repeats VBA's default under the project's selected style policy (opt-in)
- `VBA278`: a public class/form/document member name contains an underscore colliding with `<Interface>_<Member>` or `<Object>_<Event>` naming (opt-in)
- `VBA279`: a non-Private `Enum` is declared inside a worksheet or workbook document module (opt-in)
- `VBA280`: a public-facing `Property Let`/`Set` has no matching `Property Get`, forming a write-only API (opt-in)
- `VBA281`: a public member matches a verified implemented `<Interface>_<Member>` binding or an event handler is declared explicitly `Public` (opt-in)
- `VBA282`: a module with a predeclared default instance references its own module name, binding to the shared instance rather than `Me` (opt-in)
- `VBA283`: `IsMissing` does not receive a direct Optional Variant parameter from the containing procedure (default-on)

`VBA203` correlates each changed `Application` property with its saved prior
value across control-flow joins. A path on which the property was never changed
does not invalidate restoration coverage for a dirty path that saved and
restored the value. `Err.Raise` has no normal lexical continuation, and matching
direct `If` guards may establish a conditional save/restore pair only when they
read the same resolved bindings and those bindings are not written between the
guards. A restore that may use an uninitialized or overwritten saved value, or
an error path that can fail before reaching restoration, remains diagnostic. A
recognized saved-value restore is the cleanup boundary even on its own
exceptional edge; failures inside the restoration assignment are outside this
rule, as they are for the other resource-lifecycle analyses.

Projects should disable configurable analyzer rules with `[analyze].disabled_rules` using stable diagnostic IDs, for example `disabled_rules = ["VBA205", "VBA211"]`. Legacy per-rule booleans remain accepted for compatibility, but emit deprecation warnings. If a legacy boolean enables a rule that is also listed in `disabled_rules`, `disabled_rules` takes precedence and xlflow emits a conflict warning.

`[analyze].disabled_rules` uses the same case-insensitive lookup, deterministic
duplicate removal, unknown/non-configurable rejection, warning, and precedence
contract as `[lint].disabled_rules`.

Configurable analyzer rule IDs map to legacy keys as follows: `VBA201` = `detect_range_find_nothing_check`, `VBA202` = `detect_object_use_before_set`, `VBA203` = `detect_application_state_restore`, `VBA204` = `detect_error_handler_fallthrough`, `VBA205` = `forbid_unqualified_excel_objects`, `VBA206` = `detect_byref_argument_mismatch`, `VBA207` = `detect_dictionary_collection_guard`, `VBA208` = `detect_redim_preserve_dimension`, `VBA209` = `detect_object_array_comparison`, `VBA210` = `detect_function_return_path`, `VBA211` = `detect_excel_object_member_mismatch`, `VBA212` = `detect_non_short_circuit_object_guard`, `VBA213` = `detect_dictionary_iteration_value_usage`, `VBA214` = `detect_leaked_on_error_resume_next_scopes`, `VBA215` = `detect_stateful_excel_call_arguments`, `VBA216` = `detect_worksheet_root_mismatch`, `VBA217` = `detect_unstable_last_row_patterns`, `VBA218` = `detect_excel_api_failure_contracts`, `VBA219` = `detect_resource_leaks`, `VBA220` = `detect_event_handler_reentry`, `VBA221` = `detect_application_state_call_effects`, `VBA222` = `detect_public_api_type_safety`, `VBA223` = `detect_hardcoded_secrets`, `VBA224` = `detect_untrusted_data_flow`, `VBA225` = `detect_excel_cell_access_in_loops`, `VBA226` = `detect_range_value_array_shape`, `VBA227` = `detect_array_lifecycle_safety`, `VBA230` = `detect_dictionary_compare_mode_order`, `VBA231` = `detect_dictionary_loop_materialization`, `VBA232` = `detect_dictionary_key_normalization`, `VBA233` = `detect_late_bound_dictionary_constants`, `VBA234` = `detect_collection_iteration_mutation`, `VBA235` = `detect_collection_index_origin`, `VBA236` = `detect_unsafe_command_construction`, `VBA237` = `detect_error_suppression_propagation`, `VBA238` = `detect_loop_invariant_excel_object_resolution`, `VBA239` = `detect_unsafe_sql_construction`, `VBA240` = `detect_risky_module_state`, `VBA241` = `detect_redim_preserve_in_loops`, `VBA242` = `detect_expensive_full_range_operations`, `VBA243` = `detect_value2_performance_opportunities`, `VBA244` = `detect_procedure_call_cycles`, and `VBA245` = `detect_unsafe_file_path`.

`VBA246` maps to `detect_unsafe_http_configuration`; `VBA247` maps to
`detect_missing_http_timeout`; `VBA248` maps to
`detect_opaque_boolean_arguments`; `VBA249` maps to
`detect_deterministic_runtime_errors`; `VBA250` maps to
`detect_unsafe_select_operations`; `VBA251` maps to
`detect_implicit_approximate_lookups`; `VBA252` maps to
`detect_unavailable_worksheet_function_members`; `VBA253` maps to
`detect_implicit_default_member_access`; `VBA254` maps to
`detect_unbound_default_member_access`; and `VBA255` maps to
`detect_bang_notation`; `VBA256` maps to `detect_dead_stores`; `VBA259` maps
to `detect_unreachable_select_case`; `VBA260` maps to
`detect_worksheet_string_access`; `VBA261` maps to
`detect_application_worksheet_function_dispatch`; and `VBA262` maps to
`detect_host_bracket_expressions`.
`VBA265` maps to `detect_unused_parameters`; `VBA266` maps to
`detect_unused_private_constants`; `VBA267` maps to
`detect_unused_udt_members`; `VBA268` maps to
`detect_never_assigned_variables`; `VBA269` maps to
`detect_unassigned_variable_usage`; and `VBA270` maps to
`detect_udf_cell_reference_names`. `VBA271` maps to
`detect_option_base_paramarray_inconsistency`; and `VBA272` maps to
`detect_option_base_array_inconsistency`.
`VBA273` maps to `detect_implicit_byref_parameters`; `VBA274` maps to
`detect_assigned_byval_parameters`; `VBA275` maps to
`detect_byref_parameters_can_be_byval`; `VBA276` maps to
`detect_misleading_property_value_byref`; and `VBA277` maps to
`detect_redundant_byref_modifiers`.
`VBA278` maps to `detect_public_member_underscore_names`; `VBA279` maps to
`detect_document_module_public_enum`; `VBA280` maps to
`detect_write_only_property`; `VBA281` maps to
`detect_public_interface_event_members`; and `VBA282` maps to
`detect_predeclared_instance_access`.
`VBA283` maps to `detect_invalid_ismissing_usage`.

Analyzer rules `VBA201` through `VBA206`, `VBA208`, `VBA209`, `VBA211`, `VBA212`, `VBA214` through `VBA227`, `VBA230` through `VBA239`, `VBA241`, `VBA244`, and `VBA249` through `VBA252` are enabled by default. `VBA230` through `VBA239`, `VBA241`, and `VBA250` through `VBA252` are warning-level, non-blocking, and inline-suppressible; `VBA241` may emit `information` for a single non-nested loop with loop-invariant dimensions. `VBA237` is interprocedural and Full-only in LSP; `VBA238`, `VBA239`, `VBA241`, and `VBA249` through `VBA252` are procedure-local and available in realtime diagnostics. `VBA222` is a batch-only, warning-level, non-blocking rule; it checks public function/property return types, all public parameters, and custom event parameters. Intrinsic types and types resolved from the project or available TypeLib database are allowed. Private/unexposed project types and ambiguous names remain conservative warnings that include the type name. Unresolved external types are warned about only when the project and TypeLib resolution view is complete; missing, empty, malformed, or partial generated TypeLib data makes their absence unknown and the rule fails open for that branch. Host-required event handlers are excluded. It can be suppressed inline or with `[analyze].disabled_rules = ["VBA222"]`. `VBA240` is disabled by default, warning-level, non-blocking, inline-suppressible, and batch-only; enable it with `detect_risky_module_state` and disable it with `[analyze].disabled_rules = ["VBA240"]` for project-specific policy. `VBA242` and `VBA243` are disabled by default, information-level, procedure-local, non-blocking, inline-suppressible, and available in realtime diagnostics; enable them with `detect_expensive_full_range_operations` and `detect_value2_performance_opportunities`, respectively, or disable them explicitly with `[analyze].disabled_rules = ["VBA242"]` and `[analyze].disabled_rules = ["VBA243"]`. When enabled, full-range and Value2 opportunities outside loops use `information` and reachable loop operations use `warning`. `VBA244` is default-enabled, information-level for ordinary cycles, warning-level when dangerous effects are present, project-wide, non-blocking, inline-suppressible, and batch-only; disable it with `detect_procedure_call_cycles = false` or `[analyze].disabled_rules = ["VBA244"]`.

`VBA253`, `VBA254`, and `VBA255` are opt-in through their dedicated
configuration keys.

`VBA260`, `VBA261`, and `VBA262` are opt-in, high-precision, non-blocking,
inline-suppressible procedure-local inspections. `VBA260` is a warning-level,
batch-only rule because it requires authoritative workbook-instance metadata;
filesystem analysis derives that metadata from the configured saved OOXML
workbook, while `AnalyzeProject` requires explicit capability injection and
otherwise fails open with a structured warning. `VBA261` is information-level
and available in batch, realtime, and LSP analysis only with a complete
generated `Excel.WorksheetFunction` member set and a receiver resolved exactly
to `Excel.Application`. `VBA262` is warning-level and available in batch,
realtime, and LSP analysis; it uses raw procedure IR to distinguish host
bracket expressions from array/index syntax and qualified bracketed members.
`VBA270` is an opt-in, warning-level, non-blocking, inline-suppressible
file-local inspection available in batch, realtime, and LSP analysis; it
reports worksheet-visible `Function` declarations in standard modules whose
names parse as valid A1 or absolute R1C1 cell references within the current
worksheet limits. Their detailed contracts are defined in
[Excel semantic inspections](excel-semantic-inspections.md).

`VBA256` is an opt-in, warning-level, non-blocking, inline-suppressible
procedure-local rule available in batch and realtime analysis. It reports only
high-confidence writes to local scalar values that are not observed before an
overwrite or procedure exit. Enable it with `detect_dead_stores = true`.

`VBA259` is an opt-in, warning-level, non-blocking, inline-suppressible
procedure-local rule available in batch and realtime analysis. It reports a
`Case` item or `Case Else` branch that can never execute because earlier items
already cover every matching selector value: duplicates, items fully covered
by earlier ranges, empty `To` ranges, items a declared selector type cannot
satisfy, and `Case Else` branches on exhaustively covered finite domains.
`Option Compare` semantics are honored, and recovered syntax, cross-type
items, unknown operands, and `Date`/object selectors stay silent. Enable it
with `detect_unreachable_select_case = true`.

`VBA265` through `VBA269` are opt-in, non-blocking, inline-suppressible rules
available in batch and realtime analysis. `VBA265`, `VBA266`, `VBA268`, and
`VBA269` are warning-level; `VBA267` is information-level. Enable them with
`detect_unused_parameters`, `detect_unused_private_constants`,
`detect_unused_udt_members`, `detect_never_assigned_variables`, and
`detect_unassigned_variable_usage` respectively. They are deliberately
conservative: event handlers, `Implements` members, dynamically invoked
procedures, and host-facing signatures are excluded, and unresolved or
ambiguous shapes fail open rather than report.

`VBA271` and `VBA272` are opt-in, warning-level, non-blocking,
inline-suppressible procedure-local rules available in batch and realtime
analysis. They report only inside a module that declares `Option Base 1`:
`VBA271` reports `ParamArray` parameters, and `VBA272` reports calls whose
base name is `Array` with an explicit `VBA` receiver. `ParamArray` and
explicitly qualified `VBA.Array(...)` calls remain zero-based regardless of
`Option Base`. The `VBA.` qualifier cannot be shadowed, so `VBA272` reports
these calls without consulting call resolution. An unqualified `Array(...)`
call honors `Option Base` and is not reported. Indexed assignment targets
and calls qualified by other receivers stay silent. Their detailed
contracts are defined in
[Option Base inconsistency diagnostics](vba-option-base-diagnostics.md).

`VBA273` through `VBA277` are non-blocking, inline-suppressible,
procedure-local rules available in batch and realtime analysis. `VBA276` is
default-on; the other four rules remain opt-in. `VBA273`,
`VBA275`, and `VBA277` are information-level; `VBA274` and `VBA276` are
warning-level. `VBA275` propagates direct parameter writes through uniquely
resolved project-local positional and named `ByRef` calls; ambiguous,
external, unresolved, recovered, and conditional boundaries suppress the
finding. Event and `Implements` signatures are excluded from style and
can-be-ByVal recommendations, and arrays/`ParamArray` are excluded from
`VBA275`. Configuration rejects enabling
`detect_implicit_byref_parameters` and
`detect_redundant_byref_modifiers` together. The complete contract is in
[VBA Parameter-Passing Diagnostics](vba-parameter-passing-diagnostics.md).

`VBA278` through `VBA282` are opt-in, warning-level, non-blocking,
inline-suppressible rules for VBA class and interface public-API hazards,
available in batch, realtime, and LSP analysis. `VBA278`, `VBA280`, and
`VBA281` read procedure-symbol metadata on class, form, and document
modules; `VBA279` reads module declarations on document modules only; and
`VBA282` reports self-name references inside modules with a predeclared
default instance. Recovered symbols, conditional-compilation members,
recognized event handlers, unverified or implemented-interface bindings,
private implementations, and type-position self-name references fail open
by contract. Their detailed contracts are defined in
[VBA class/interface diagnostics](vba-class-interface-diagnostics.md).

`VBA283` is a default-on warning-level, non-blocking, inline-suppressible,
procedure-local diagnostic available in batch, realtime, and LSP analysis. It
checks only calls resolved as the VBA `IsMissing` intrinsic. A direct
`Optional Variant` parameter of the containing procedure is valid, including
when it has an explicit default; members, locals, other expressions, typed or
required parameters, and arrays are reported. Unresolved, shadowed, malformed,
recovered, and conditionally compiled calls remain silent. Its contract is in
[VBA IsMissing Diagnostics](vba-ismissing-diagnostics.md).

`VBA249` is default-enabled, `error`-level, high-precision, procedure-local,
available in batch and real-time analysis, inline-suppressible, and
non-blocking. Its `runtime-error` evidence class distinguishes a proven
execution failure from both compile-equivalent errors and warning-level
runtime-safety inference. It reports only deterministic division, conversion,
numeric-operand, and array allocation/bound failures described in
[Deterministic VBA Runtime-Error Diagnostics](vba-runtime-error-diagnostics.md).
Array allocation and bound failures are projected from the same procedure-local
array semantic result used by the compatible array diagnostics; this sharing
does not broaden the deterministic proof threshold or change duplicate
ownership with `VBA227`.
Complete default-member failures add runtime kinds
`default_member_required` and `default_member_cycle`; these remain non-blocking
runtime-error evidence.
Unknown `Variant`, late-bound, external, locale-dependent, and branch-merged
values remain silent. Disable it with
`[analyze].disabled_rules = ["VBA249"]` or suppress an intentional local case
with `xlflow:disable-line VBA249` / `xlflow:disable-next-line VBA249`.

`VBA250` is default-enabled, warning-level, medium-precision,
procedure-local, available in batch and real-time analysis, inline-suppressible,
and non-blocking. It tracks workbook and worksheet active-state facts within a
single procedure. `Workbook.Activate` establishes the workbook, while
`Worksheet.Activate` establishes both the parent workbook and worksheet;
`Worksheet.Select` requires the parent workbook and `Range.Select` requires the
owning worksheet to be known active on every reachable path. Conditional
activation, unknown calls, and helper-procedure effects remain conservative.
Use `detect_unsafe_select_operations`, `[analyze].disabled_rules = ["VBA250"]`,
or a line suppression for intentional UI navigation. `VBA250` does not replace
the independent `VB003` style diagnostic.

`VBA251` is default-enabled, warning-level, high-precision, procedure-local,
available in batch and real-time analysis, inline-suppressible, and
non-blocking. It reports a typed Excel `Match`, `VLookup`, or `HLookup` call
when the optional match-mode argument is omitted. Explicit exact or approximate
values, including named arguments and variables, are accepted; unresolved,
late-bound, user-defined same-name calls, `Lookup`, and `XLookup` remain silent.
The rule makes source intent explicit and does not determine data ordering or
the correctness of an explicitly approximate lookup. Use
`detect_implicit_approximate_lookups`, `[analyze].disabled_rules = ["VBA251"]`,
or an inline suppression for an intentional omission.

`VBA252` is default-enabled, warning-level, high-precision, procedure-local,
available in batch and real-time analysis, inline-suppressible, and
non-blocking. It reports a member call resolved against a complete generated
`Excel.WorksheetFunction` TypeLib when that member is absent. The rule uses
the normal typed member resolver rather than a hand-written worksheet-function
allowlist; missing, partial, or ambiguous TypeLib data, unresolved/late-bound
receivers, user-defined shadowing, and `Object`/`Variant` values remain silent.
For filesystem-backed CLI batch analysis, a generated manifest is complete for
this purpose only when its `catalog_revision` matches
`typedb.TypeDBCatalogRevision`. A mismatch emits the existing TypeDB load
warning and leaves positive type resolution available while making member
absence unknown. `generator_version` remains informational and does not affect
completeness.
Use `detect_unavailable_worksheet_function_members`,
`[analyze].disabled_rules = ["VBA252"]`, or an inline suppression for an
intentional exception.

`VBA253` is disabled by default, warning-level, high-precision, procedure-local,
available in batch, realtime, and LSP analysis, inline-suppressible, and
non-blocking. It reports known implicit, indexed, or recursive default-member
access and adds an additive `default_member` context with `kind`, `binding`,
`expected_context`, `member`, and `depth`. Use
`detect_implicit_default_member_access = true`,
`[analyze].disabled_rules = ["VBA253"]`, or an inline suppression for an
intentional implicit access.

`VBA254` is disabled by default and becomes an information-level,
medium-precision, procedure-local diagnostic when
`detect_unbound_default_member_access` is enabled. It reports unbound,
late-bound, or incomplete default-member access and may use `warning` when the
configured policy escalates it. `VBA255` is likewise disabled by default and
uses `detect_bang_notation` to report high-precision information/warning
diagnostics for `receiver!name` bang notation. Both are non-blocking,
inline-suppressible, and available in batch, realtime, and LSP analysis.
Incomplete, stale, curated-only, ambiguous, `Object`, `Variant`, and dynamic
type information never supports `VBA253` or `VBA249`; when enabled, `VBA254`
may report that binding uncertainty as advisory evidence.

Complete default-member failures remain owned by `VBA249` as non-blocking
runtime-error evidence with kinds `default_member_required` and
`default_member_cycle`. `VBA202` retains
exclusive ownership of proven error-91 object-use-before-`Set`/`Nothing`
cases.

`VBA245`, `VBA246`, and `VBA247` extend the default-enabled analyzer set. All three are
warning-level, non-blocking, inline-suppressible, procedure-local, and
available in realtime diagnostics as well as batch analysis.

`VBA248` is disabled by default. It is a warning-level, non-blocking,
inline-suppressible, procedure-local rule available in realtime diagnostics and
batch analysis. Enable it with `detect_opaque_boolean_arguments`; named
arguments suppress the single-literal heuristic, while multiple positional
Boolean literals remain a high-confidence call-site finding. Declaration-level
Boolean-control measurements are emitted by `xlflow metrics` independently and
do not create analyzer findings.

`VBA202` is a batch-only, interprocedural warning for an object variable that
may be dereferenced before a definitely non-`Nothing` value is proven on every
reachable path. The CFG tracks object state through normal and exceptional
edges, branch joins, early exits, error-handler paths, explicit `Set obj =
Nothing` resets, and `ByRef` mutations. Locals, parameters, module-level
objects, and persistent `Static` locals are included; each scope starts in its
appropriate `Nothing`/maybe-`Nothing` state rather than being assumed
initialized. Explicit VBA line-continuation markers in a call are syntax-only
and do not create argument slots, so object state follows the actual argument
positions across such calls. `As New` declarations, constructor expressions, intrinsic object
factories rooted at `ThisWorkbook` or `Application`, `Controls.Add` factories
reached through a proven non-`Nothing` receiver, and unique project-local
function/property summaries that guarantee a non-`Nothing` return establish
initialized state. `Range.Find` remains nullable even when rooted at an
intrinsic receiver. A callee or function with any path that can return
`Nothing`, fail before assignment, or leave a `ByRef` object
uninitialized does not establish that fact. Unresolved or ambiguous calls do
not initialize arguments. Member, default-member, and index receivers are
checked, while type references and member names alone are not object-variable
reads. Safe use requires a dominating proof across all reachable paths; an
explicit reset or a possibly empty loop therefore invalidates later use until
another definite initialization.

Known late-bound Dictionary cache values are carried through a proven item
assignment, including object-producing `VBScript.RegExp.Execute` results.
For a persistent local Dictionary, `If Not cache(key) Then` may discard only
the absent branch when the procedure proves that no keyed write or alias can
mutate the Dictionary; dynamically different-looking keys are not assumed to
remain distinct across invocations. Scalar project-local helpers may refine a
module Object on a nonzero result only when every nonzero result assignment is dominated by
that field's non-`Nothing` guard; arbitrary numeric return values do not create
an object proof.

Resolved, visible project-local Boolean predicates also refine the matching
true branch when their single object parameter is protected by an explicit `Is
Nothing` exit or when every true result is assigned only after a successful
member access under a terminating `On Error GoTo` handler. A result assigned
only on an exception-handler path does not establish the contract, and an
unresolved or ambiguous same-name call remains conservative. The predicate's
own member access remains subject to the normal `VBA202` check; this contract
only proves that a caller reaching the true branch supplied a non-`Nothing`
object. The true branch of a negated predicate remains nullable. The
`IsExcelTable` type fact is limited to that exact predicate name.

Private project-local object procedures may additionally establish parameter
entry state when every reachable direct call site supplies a definitely
non-`Nothing` object. `ByVal` calls and resolved `ByRef` calls that only read
the parameter preserve the caller's state; a `ByRef` callee that can write the
reference must have its own definite non-`Nothing` assignment summary before
the state is propagated. Public, unresolved, ambiguous, and dynamically bound
boundaries remain conservative. Successful Excel member/factory expressions
such as `Workbook.Worksheets(1)`, `Worksheet.Range(...)`, `Range.Resize(...)`,
and `Shapes.AddShape` establish the assigned result on their normal
continuation, but not under `On Error Resume Next`; known MSXML object-producing
members such as `SelectNodes` and `createElement` follow the same successful-
continuation rule. Nullable `Range.Find` results remain excluded. Form-code
`Me.<control>` expressions are treated as
designer-created objects when passed to a private helper. `TypeName` and
`Is Nothing` guards, boolean open/cleanup flags, and exceptional-only
`Err.Number` branches refine the CFG state. Recognized boolean open/cleanup
flags are named from the object identifier and must start with that object name
and end with `Opened`, such as `streamOpened`; arbitrary `IsOpen`/`Open` names
are not inferred by this rule. A normal continuation after a
known `Err.Raise` is not treated as reachable.

`VBA212` is warning-only, non-blocking, inline-suppressible, and available in
batch and realtime analysis. It pairs guards and unsafe operands by their AST
access path, including nested members and array/Collection/Dictionary index
calls. `IsArray` is paired only with index, `LBound`, or `UBound` operations;
general array allocation and dimension safety remains owned by `VBA227`.
`And`, `Or`, `IIf`, `Choose`, and `Switch` operands are eager in VBA, so a
matching access in a different operand is reported while value-only and
independently safe operands are ignored. Built-ins are recognized only when a
same-project procedure with that name does not resolve. Property getters are
reported only when a unique project getter has a proven direct or propagated
effect; batch analysis resolves the project, while realtime analysis uses the
active document only. Unknown, ambiguous, external, and effect-free getters,
and standalone getter predicates, remain allowed.

`VBA223` is also default-enabled, non-blocking, file-local, and realtime. It uses structural credential patterns, ignores obvious placeholders where possible, and redacts source snippets with `[REDACTED]`.

`VBA226` is default-enabled, non-blocking, warning-level, inline-suppressible, and supported in batch and real-time analysis. Its legacy configuration key is `detect_range_value_array_shape`; add `VBA226` to `[analyze].disabled_rules` to disable it. Known single-cell values are scalars, known multi-cell values are two-dimensional arrays, and dynamic or merged shapes remain uncertain unless unsafe consumption or a statically proven mismatch is visible.

For `VBA226`, the configurable analyzer mapping is `VBA226 = detect_range_value_array_shape`.
`VBA227` is default-enabled, non-blocking, warning-level, inline-suppressible, and supported in batch and real-time analysis. It uses a conservative CFG allocation lattice (`allocated`, `unallocated`, and `unknown`) for fixed, dynamic, multidimensional, object, and Variant arrays. It reports unallocated bound/access operations, invalid dimensions or known bounds, fixed-array `ReDim`, incompatible `Erase`, known scalar bound/iterable sources, and impossible constant `ReDim` bounds. Unknown Variant operations remain fail-open. The shared state supplies `VBA208` `ReDim Preserve` findings and object-array missing-`Set` findings under `VBA101` / `VBA102`, which retain their existing ownership and configuration contracts. Unique project-local Function and Property Get return assignments may establish an array value; mixed, recursive, ambiguous, and external returns remain unknown. Batch summaries may use project-local files, while project-aware real-time summaries use the active document and its reachable project-document closure; unrelated documents remain outside the context. `Range.Value` / `Value2` shape findings remain owned by `VBA226` and are not duplicated. Disable it with `[analyze].disabled_rules = ["VBA227"]` or use `detect_array_lifecycle_safety`.
The analyzer materializes one immutable procedure-local array semantic result
for these compatible projections. The result is discarded with the current
analysis revision, is read-only during projection, and does not contain
diagnostic policy. `VBA227` retains its source-line lifecycle ordering and
exceptional-edge policy; `VBA226` retains its independent `Range.Value` shape
lattice and may use a secondary pass. These compatibility policies are not
weakened to make the shared preparation possible.
Conditional `ByRef` output helpers that exit on a zero collection/count and
`ReDim` from that count are carried only into matching positive-count branches,
including numeric `Select Case` clauses; the helper does not establish an
unconditional allocation. `Select Case` case-local accesses receive the
case-specific CFG state.
For `VBA227`, the configurable analyzer mapping is `VBA227 = detect_array_lifecycle_safety`.
The shared state also exposes operation shapes (`scalar`, fixed-array rank,
dynamic-array rank/unknown, `Variant`, and `unknown`) to array-sensitive
validation. Runtime-only checks such as incompatible `Erase`, scalar
`ReDim`, proven non-array bounds, and non-iterable `For Each` sources remain
warning-level and non-blocking; compile-equivalent declaration and assignment
contracts use their canonical error diagnostics. `VB023` continues to own the
`For Each` control-variable contract, while unknown, external, and unresolved
`Variant` iterable sources remain fail-open.
`VBA224` is a non-blocking, inline-suppressible warning. It tracks only within one procedure, treats parameters and the documented external-input APIs as untrusted sources, reports the documented sensitive APIs as sinks, and labels unsupported transformations as unknown. Literals and explicit constant/allowlist branches are accepted; only the narrow `EncodeURL` contract is accepted for HTTP URLs, while generic `Trim`, `CStr`, `Replace`, `IsNumeric`, and `Len` do not remove taint. Inter-procedure propagation is not performed in v1. `VBA206` uses resolved project-local signatures, supports positional and named arguments, and skips ByVal and ParamArray parameters. It remains a warning for literals, computed values, parenthesized arguments, properties, members, and array elements passed ByRef; its inline/configuration suppression contract is unchanged. Literal arguments are evaluated as temporary values and therefore never escalate to `VBA228`, even when their apparent literal type differs from the declared parameter type. `VBA228` owns only explicit statically incompatible bare value/object/array variables and `Long`/`LongPtr`/`LongLong` mismatches, including named arguments, and cannot be suppressed by `VBA206` settings. Array-valued Function return slots retain their array shape, local values shadow same-named project procedures, and a project type qualified by the resolved callee's declaring module is the same type as that callee's unqualified declaration. Types qualified by a different module remain incompatible. `Object`, `Variant`, `Any`, unresolved calls, and late-bound types do not produce a certain `VBA228` claim. `PtrSafe Declare` pointer-width warnings remain under `VBA206`. Rules `VBA207`, `VBA210`, and `VBA213` are disabled by default and can still be enabled with their legacy `[analyze]` booleans during the compatibility window. `VBA207` emits `warning` only when absence is definite and `information` when existence cannot be proven either way. `VBA214` accepts one compatibility probe followed by immediate restoration (with optional `Err.Number`/`Err.Description` inspection and `Err.Clear`), but reports wider scopes and any un-restored exit. `VBA225` is enabled in batch and real-time analysis, non-blocking, and warning by default; nested-loop context does not change severity. The shared Dictionary/Collection state, helper-summary limits, accepted guards, and ownership boundaries for `VBA207`, `VBA213`, and `VBA230` through `VBA235` are defined in [VBA Dictionary and Collection Safety Analysis](vba-dictionary-collection-safety.md). Analyzer diagnostics `VBA101` through `VBA106` are always enabled.

`VBA236` is warning-only, non-blocking, inline-suppressible, and available in
batch and real-time analysis. It owns process-launch findings for VBA `Shell`,
`WScript.Shell.Run`/`Exec`, `Shell.Application.ShellExecute`, and Win32
`ShellExecute` variants. The additive `command_execution` context records
launcher/interpreter, command role, origin state, and a `risk_class` of
`injection` or `process_launch`, paired with a `risk_kind` of
`tainted_command_text`, `unknown_origin`, `credential_exposure`,
`observability`, or `unquoted_executable_path`. Only a known tainted origin
in a known executable or interpreter-command role is a potential injection
claim; unknown origins remain general process-launch risk. See [VBA Command Execution Safety](vba-command-execution-safety.md)
for sink ownership, receiver aliasing, Windows quoting, nested `cmd /c`
metacharacters, PowerShell `-File` guidance, secret handling, and the
VBA224 non-overlap contract.

`VBA237` follows reachable CFG error outcomes through uniquely resolved
project-local calls and reports the handler, cleanup label, `On Error Resume
Next` statement, or ignored Boolean call result where failure information is
lost. Ambiguous, unresolved, external, and dynamic calls preserve uncertainty
without creating a definitive finding. Intentional rethrow, explicit Boolean
failure returns, explicit fallback returns, explicit `Resume`, and narrow
checked probes are accepted. The detailed contract is defined in [VBA Error
Suppression and Propagation Analysis](vba-error-propagation-analysis.md).

`VBA238` is warning-only, non-blocking, inline-suppressible, and available in
batch and real-time analysis. It compares normalized Excel member chains inside
reachable loops and reports repeated chains whose constant receivers and
arguments do not depend on the active loop variable. Constant workbook,
worksheet, table, named-range, pivot-table, and chart lookups are eligible;
iterator-dependent expressions such as `Cells(i, 1)` and trivial local-variable
access are not. The finding suggests extracting the chain into a local object
before the loop. Disable it with `[analyze].disabled_rules = ["VBA238"]` or
the compatibility key `detect_loop_invariant_excel_object_resolution`.

`VBA239` reports procedure-local SQL construction that combines external input,
dynamic identifiers, locale-sensitive values, manual quoting, or wildcard input
before execution. It is warning-only, non-blocking, realtime, and inline-
suppressible; disable it with `[analyze].disabled_rules = ["VBA239"]` or use
the corresponding inline suppression comment.

`VBA241` defaults to warning, is non-blocking and inline-suppressible, and is available in
batch and real-time analysis. It reuses the existing `ReDim Preserve` parser
and dimension analysis to report reachable resizes in every supported `For`,
`For Each`, `While`/`Wend`, and `Do`/`Loop` form. A single non-nested loop whose
dimension expressions are independent of loop variables is classified as a
repeated constant-size reallocation and may use `information`; a dimension
that references the current or an outer loop variable, or any finding nested
at depth two or greater, uses `warning`. The message distinguishes the two
cases and recommends preallocation or geometric capacity growth. Fixed-array
and scalar targets remain with the existing allocation/correctness rules, and
non-final-dimension validity remains owned by `VBA208`. Disable it with
`[analyze].disabled_rules = ["VBA241"]` or the compatibility key
`detect_redim_preserve_in_loops`.

`VBA242` is disabled by default and becomes an information-level,
non-blocking, inline-suppressible diagnostic in batch and real-time analysis
when `detect_expensive_full_range_operations` is enabled. It recognizes
full-row, full-column, full-sheet, and direct or unbounded `UsedRange` shapes
only when they feed formula/value assignment, calculation, formatting,
find/replace, or sorting operations. Explicit bounded ranges, bounded
`Resize`, and bounded `Intersect` forms are accepted. A reachable loop
escalates the finding to `warning`; outside loops it remains `information`.
Disable it explicitly with `[analyze].disabled_rules = ["VBA242"]`, and
suppress an intentional one-time whole-range operation with
`xlflow:disable-line VBA242` or `xlflow:disable-next-line VBA242`.

`VBA243` is disabled by default and becomes an information-level,
non-blocking, inline-suppressible diagnostic in batch and real-time analysis
when `detect_value2_performance_opportunities` is enabled. It reports only
bulk or repeated `Range.Value` transfers with a strong performance signal and
does not recommend `Value2` when Date or Currency coercion appears intentional.
Use `[analyze].disabled_rules = ["VBA243"]` or an inline suppression for an
intentional `Value` transfer.

`VBA244` is default-enabled and batch-only. It reports one finding per cyclic
strongly connected component (SCC), using only uniquely resolved project-local
calls. An SCC is cyclic when it has multiple procedures or a self-edge. The
normal analyzer does not enumerate elementary cycles; the explicit
graph-inspection API retains exhaustive cycle output. The finding's additive
`call_cycle` JSON context contains a deterministic closed representative path,
aligned call-site edges, cross-module and event-handler identities, dangerous
effect evidence, and reachable resolution uncertainty. Context is aggregated
from all SCC members and confirmed edges. Ordinary recursion is `information`;
event handlers, Application-state changes, error suppression, workbook
acquisition, and VBA file acquisition elevate the finding to `warning`.
Unresolved or ambiguous calls never prove or close a cycle, and uncertainty
alone does not elevate severity. Suppress an intentional cycle with
`[analyze].disabled_rules = ["VBA244"]` or an inline
`xlflow:disable-line VBA244` comment.

`VBA245` is default-enabled, warning-level, procedure-local, realtime, and
inline-suppressible. It reports unsafe destructive and state-dependent file
paths, including empty/root, relative/current-directory, wildcard, traversal,
unchecked-overwrite, same-source/destination, external-input, and missing
temporary cleanup risks. Its additive `file_operation` context identifies the
operation, path role, risk class, risk kind, origin, trusted anchor, and known
overwrite policy. Disable it with
`[analyze].disabled_rules = ["VBA245"]`; when disabled, `VBA224` remains the
compatibility fallback for its legacy destructive-file and SaveAs sinks;
non-destructive workbook-open flows remain under `VBA224`.

Its legacy configuration key is `detect_unsafe_file_path`.

`VBA246` and `VBA247` are default-enabled, warning-level, procedure-local,
realtime, non-blocking, and inline-suppressible. `VBA246` recognizes common
early- and late-bound XMLHTTP, ServerXMLHTTP, and WinHTTP identities and reports
plain-HTTP credential use, credentials in URLs, authorization logging,
certificate-validation bypass, obsolete TLS protocols, sensitive module
constants used by HTTP, and an HTTP response saved through ADODB.Stream and
launched from the same executable/script path. `VBA247` independently reports
ServerXMLHTTP and WinHTTP `Send` operations that lack a timeout on every
reaching path or use a known `0`/`-1` unbounded component; dynamic values and
XMLHTTP remain unclassified.

The additive `http_security` and `http_reliability` JSON contexts expose only
API/classification metadata, header names, credential-free origins, and timeout
state. They never expose header values, URL userinfo, path, query, or fragment;
credential-bearing findings replace string literals and comments in
`nearby_code` with `[REDACTED]`. When `VBA246` owns the same HTTP source/sink,
the generic `VBA224` projection is suppressed. Disabling `VBA246` restores the
existing generic fallback. See [HTTP Transport Security Analysis](http-transport-security-analysis.md).

The legacy-compatible keys are `detect_unsafe_http_configuration` for
`VBA246` and `detect_missing_http_timeout` for `VBA247`. Either rule can also
be disabled with `[analyze].disabled_rules` or suppressed inline.

`VBA248` is disabled by default and detects opaque Boolean control arguments at
call sites. A call with at least two positional literal `True`/`False` values is
reported even when its target cannot be resolved. A single positional literal
is reported only for a uniquely resolved target with at least two optional
Boolean parameters; named values are excluded from the positional count and
suppress this single-literal case. The finding adds an `opaque_boolean` JSON
context with literal/named counts and, when available, resolved parameter
names. Use named arguments, an enum, or separate procedures to make intent
explicit. Enable it with `detect_opaque_boolean_arguments`, disable it with
`[analyze].disabled_rules = ["VBA248"]`, or suppress an intentional call inline.
The declaration-level Boolean metrics are emitted by `xlflow metrics` and are
not analyzer diagnostics.

`VBA205` is warning-only and procedure-local. It identifies the ambiguous root object and recommends an explicit workbook, worksheet, range, or captured `Workbooks.Open` result. The analyzer resolves procedure IR symbols before reporting a root: local variables, parameters, module/project procedures, and member receivers that shadow names such as `Range`, `Cells`, `Rows`, and `Columns` are not Excel roots. Procedure declarations, module `Attribute` lines, and other non-executable source are not scanned as accesses. Explicit `Application` roots remain eligible because they still depend on the active Excel application state. Interactive macros may retain intentional active-selection behavior by suppressing the specific line with `xlflow:disable-line VBA205`, or by disabling `VBA205` for the project.

Local Linux/macOS `doctor --workbook` checks saved-file readability only, reports `diagnostics.saved_workbook_readable`, and does not assert Excel/VBIDE access. An unreadable configured file fails with `doctor_saved_workbook_unreadable` (exit 3).
