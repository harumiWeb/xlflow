---
name: xlflow
description: Use when an AI agent needs to develop VBA or UserForms, build an xlsm artifact, or test, debug, or validate an Excel workbook with xlflow. Routes source-only, saved-file, and live Excel workflows to focused references.
---

# xlflow Skill

## Purpose

Use xlflow to produce evidence appropriate to the task: source diagnostics,
saved-workbook generation, focused tests, macro execution, or workbook inspection.
For artifact-only work, validate the generated file and report that VBE compile
and runtime validation were not performed. Behavioral claims need execution or
workbook evidence; generating an artifact alone does not prove them.

This Skill is an orchestration contract. Use `xlflow docs list` and
`xlflow docs show <topic>` for task procedures bundled with the installed
executable. Use command help for exact syntax, structured output for results,
and `xlflow capabilities --json` for execution metadata. Load a specialized
reference before taking on the matching workflow.

## Quick Orientation

When xlflow is unfamiliar, a needed capability is not in this map, or installed
behavior may differ from prior knowledge, start with `xlflow --help` and
`xlflow docs list`. Read `xlflow docs show sync-workbook` when choosing between
source, saved-file, and live Excel authority, `xlflow docs show release-artifacts`
for pack or build, or `xlflow docs show inspect-workbook` for inspection and
UserForm paths. Use command-specific help when inputs or options are unclear.

Use this map to choose the first command for a goal. It is a discovery aid, not a
complete CLI reference; read structured output and load the named reference for
the next decision.

| Goal                                      | Start with                                                                              | Use it when                                                                                           |
| ----------------------------------------- | --------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------- |
| Discover available capabilities           | `xlflow --help`                                                                         | xlflow is unfamiliar or the needed feature is unknown                                                 |
| Check source, workbook, and session state | `xlflow status --json`                                                                  | before workbook work or after a failure                                                               |
| Diagnose Excel, COM, or VBIDE setup       | `xlflow doctor --json`                                                                  | automation cannot be trusted                                                                          |
| Export workbook VBA into source           | `xlflow pull --json`                                                                    | let xlflow choose saved-file or live Excel authority safely                                           |
| Force export from live Excel              | `xlflow pull --backend excel --session --json`                                          | the live workbook is explicitly authoritative                                                         |
| Export saved `.xlsm` VBA without Excel    | `xlflow pull --backend file --json`                                                     | saved file is authoritative and any UserForms use sidecar code authority                              |
| Find a runnable entrypoint                | `xlflow macros --session --json`                                                        | the macro name is not already proven                                                                  |
| Check source before Excel import          | `xlflow lint --json` and `xlflow analyze --json`                                        | after source edits                                                                                    |
| Estimate refactor blast radius            | `xlflow impact Module.Procedure --json`                                                 | changing existing behavior; load [code analysis](references/code-analysis.md)                         |
| Import edited source into Excel           | `xlflow push --fast --session --no-save --json`                                         | source validation passes                                                                              |
| Apply source to saved `.xlsm` headless    | `xlflow push --backend file --json`                                                     | no Excel/host needed; workbook must be closed and no live session may own it                          |
| Build an artifact from a template         | `xlflow pack --template templates/Base.xlsm --out dist/Release.xlsm --json`             | source is authoritative; load [pack guidance](references/pack.md)                                     |
| Build an artifact without a template      | `xlflow pack --blank --out dist/Release.xlsm --json`                                    | fixed ThisWorkbook + Sheet1 profile; load [pack guidance](references/pack.md)                         |
| Orient in an unfamiliar VBA project       | `xlflow architecture --module ModuleName --json`                                        | source-only overview; load [code analysis](references/code-analysis.md)                               |
| Run repeatable behavior checks            | `xlflow test --session --no-save --json`                                                | tests cover the behavior; load [testing](references/testing.md)                                       |
| Run a macro with diagnostics              | `xlflow run Macro.Name --diagnostic --headless --session --json`                        | tests do not cover the intended behavior                                                              |
| Inspect values, formulas, or styles       | `xlflow inspect range --sheet Result --address A1:F20 --include-style --session --json` | an observable cell result is required                                                                 |
| Inspect rendered workbook output          | `xlflow export-image --sheet Sheet1 --range A1:M21 --out preview.png --session --json`  | layout, styles, charts, or appearance are requirements                                                |
| Find headless UI boundaries               | `xlflow inspect-gui --json`                                                             | headless execution may cross dialogs, forms, or UI hooks; load [UI guidance](references/xlflow-ui.md) |
| Persist or close verified work            | `xlflow save --session --json`; `xlflow session stop --json`                            | only after the proof loop is complete                                                                 |

Treat `inspect workbook` as workbook metadata and `inspect range` as value or
style evidence. Treat `export-image` as the required proof when the acceptance
criteria include rendered appearance; inspect the generated image before saving.

## Core Invariants

- Determine the authoritative source before editing. When source and workbook
  state disagree or their freshness is unclear, establish the source of truth
  through xlflow before changing either copy.
- For iterative Excel work, use one xlflow session from orientation through
  verification. Start a managed session for a closed workbook; attach to the
  configured workbook when the user already has it open in Excel. Do not create a
  separate Excel instance for a workbook the user expects to remain open.
- Edit source-controlled artifacts, not VBA embedded directly in the binary
  workbook. Use workbook-state edits only when the task is explicitly workbook
  state or visual work and does not change production VBA.
- Treat unsaved session state as newer than the saved workbook. Inspect the live
  session or save it before relying on a disk-backed observation.
- Use structured JSON output for agent-facing commands. Read returned status,
  diagnostics, warnings, and recovery state rather than inferring success from
  terminal text or the absence of errors.
- Write code that passes xlflow lint and analysis without unnecessary
  suppression. Use a local suppression only for an intentional, understood
  exception; never suppress a finding xlflow marks as preflight-blocking or
  non-suppressible.
- If `recovery.required=true` or a recovery-required error is returned, stop
  normal workbook operations. Do not save or blindly retry. Load
  [references/recovery.md](references/recovery.md) and complete its workflow
  before resuming.
- Treat unresolved or ambiguous structural analysis as uncertainty. An empty
  confirmed caller list is not proof that no dependency exists when unresolved
  edges remain.
- Unattended agent workflows must not depend on raw interactive Excel UI. Keep
  GUI entrypoints thin and separate their core business logic so it can be tested
  or run headlessly when needed.

## Orientation Decisions

Before editing, answer these questions from project configuration, source, and
structured xlflow state:

1. Is source or the workbook authoritative, or must a pull reconcile the source
   tree first?
2. Is there an existing user-owned workbook that must be attached, or should
   xlflow start the managed development session?
3. Is the requested change source behavior, workbook state, form design,
   formulas, UI behavior, or a combination that requires a specialized
   reference?
4. Does the change alter existing behavior enough to require structural impact
   analysis before source inspection or test selection?
5. What observable result will prove the task: a focused test, macro result,
   diagnostic, worksheet value, form state, or rendered workbook output?

Choose the workbook boundary before choosing a session: Excel push updates the
live development project; file push updates the configured closed saved `.xlsm`;
pack creates a separate `.xlsm` artifact from source plus a template or the blank
profile. File push and pack need no Excel session. Load [forms](references/forms.md)
for Designer/code authority and [pack](references/pack.md) for artifact generation.

Do not begin a normal source edit while these decisions are unknown. When the
workbook is authoritative, pull into the configured source artifacts first; when
source is authoritative, push it through xlflow rather than manually importing
VBA in the VBE.

## Quick Start: Normal Source Change

For a typical source-backed change verified in Excel, use this session-first loop.
Replace the focused test, macro, and inspection target with evidence returned by
xlflow or the project contract.

On WSL, first run `export XLFLOW_WSL=1` for every Windows command in this loop.
Native Windows needs no WSL opt-in.

```bash
xlflow status --json
# If its structured result reports recovery required, stop here and load
# references/recovery.md. Do not start, attach, pull, push, run, test, inspect,
# or save until recovery is complete.
# Use this for a closed workbook that xlflow should manage:
xlflow session start --json
# Instead, if the user already has the configured workbook open:
# xlflow session attach --json

# Run this before editing only when the workbook is authoritative or freshness is unclear.
xlflow pull --session --json

# Edit source-controlled artifacts, then validate them before importing to Excel.
xlflow lint --json
xlflow analyze --json
xlflow push --fast --session --no-save --json

# Prefer this focused existing test while iterating.
xlflow test --filter Module.TestName --session --no-save --json
# Instead, when no relevant test exists, run the intended entrypoint with diagnostics.
xlflow run --diagnostic --headless --session --json

# Inspect the live result when workbook state or appearance is part of the proof.
xlflow inspect workbook --session --json

# When tests exist, run broader affected verification, then persist deliberately.
xlflow test --session --no-save --json
xlflow save --session --json
xlflow session stop --json
```

The default `pull --json` selects the fastest safe backend and reports
`backend`, `backend_selection`, `selection_reason`, and source authority. Use
`pull --backend file --json` only when the saved `.xlsm` is explicitly the
source of truth; it never reads unsaved session state. It can publish canonical
UserForm Designer YAML and code sidecars when `code_source = "sidecar"`, but it
does not generate compatibility `.frm` / `.frx` exports. File-pulled specs mark
those artifacts unsynchronized. Canonical spec plus sidecar file push and pack
can use the spec directly; operations that import the stale `.frm` still fail
with `FRM201`. Use an Excel pull to refresh compatibility exports before that
import path. See [forms](references/forms.md) before switching code authority.

`push` defaults to `file` on Linux (including WSL) and macOS and `excel` on Windows and explicitly delegated WSL.
The Excel backend imports VBA through VBE and compiles it. The file backend
rebuilds the saved `.xlsm` headlessly. Choose the file backend when Excel is unavailable or
the run is headless and the workbook is closed; it refuses to overwrite a
workbook that is open or owned by a live session, and it reports
`vbe_validation="not_performed"` because no compile happened — prove behavior
afterwards with `xlflow test`/`run` when compile evidence matters. It can add and
edit supported UserForms from canonical specs, including BMP/JPEG Image assets.
Omitted forms remain; `[pack].userform_topology` does not change file push.
For a separate release artifact, use [pack](references/pack.md).

Run `xlflow doctor --json` when Excel, COM, VBIDE access, or macro execution
cannot be trusted. Do not run both session start and attach: choose attach for
the user-open configured workbook and start for a new managed session. Omit pull
when source is already established as authoritative; do not omit it merely to
avoid resolving an unknown source-of-truth conflict.

This is the executable default, not a complete command reference. Load the
specialized reference when its task changes command selection, inputs, or proof.

## Validation Decisions

For standalone `xlflow analyze --json`, read the final `analysis_outcome`.
With `clean`, continue to the remaining validation steps. With `findings`,
review the nonblocking `analysis` results. With `blocking_findings`, address
the blocking diagnostics and rerun analysis before importing the source. On a
failed run with the field absent, inspect `error.code` and the exit code, then
resolve the configuration, preflight, or execution problem and rerun analysis.
On older xlflow versions, use the status, error code, exit code, and analysis
payload together.

Use the smallest proof that exercises the requested behavior, then expand it:

- Select a focused existing test when one covers the changed behavior.
- Run the intended macro when tests do not exercise the behavior.
- Inspect live workbook state when the proof has not been saved; inspect the
  saved workbook only after it is the state intended for review.
- Include visual inspection when layout, styles, charts, or form rendering are
  requirements rather than incidental implementation details. Export and inspect
  an image before saving when rendered appearance is an acceptance criterion.
- Run the wider affected test set before finalizing a behavior or dependency
  change, especially after a public or shared-code refactor.

If diagnostics identify the cause, fix the source and repeat the proof loop. If
they do not, load the debugging reference before adding instrumentation. Never
trade structured diagnostics for a raw GUI dialog unless a human explicitly owns
that interaction.

## Canonical Development Loop

For work verified in live Excel, follow this loop. Artifact-only work uses the
generation and completion criteria in [pack](references/pack.md).

1. **Orient.** Read project configuration, inspect the relevant source and
   current xlflow state, determine source authority, and use the Quick Start
   commands to start or attach the appropriate session.
2. **Analyze structural impact when relevant.** Before changing existing behavior,
   load [references/code-analysis.md](references/code-analysis.md) when the
   change may affect callers, callees, modules, types, or tests.
3. **Plan.** Choose the smallest source change, relevant proof, and any required
   workbook observation before editing.
4. **Edit.** Change the authoritative source artifacts. Pull first when the
   workbook is authoritative.
5. **Validate source.** Run lint and analysis before importing source into Excel,
   then resolve relevant findings.
6. **Push/import.** Import validated source into the active development workbook
   and keep the proof loop reversible until evidence supports saving.
7. **Prove focused behavior.** Prefer the focused relevant test; otherwise run
   the intended macro or behavior with an appropriate unattended or human-led
   workflow.
8. **Inspect the workbook result when relevant.** Observe the live workbook or a
   saved snapshot according to the state being proved, including visual output
   when appearance is part of the requirement.
9. **Broaden verification.** Run the wider affected test set and re-check
   structural impact after a dependency-changing refactor.
10. **Persist deliberately.** Save only when the verified workbook changes should
    persist, then stop the session. Recovery-required state is the exception:
    follow the recovery reference instead of saving.

Use the session loop for live Excel development. Source-only analysis and
saved-file generation are separate workflows; do not start Excel merely to run
pack or file push. Load their references and report the evidence those paths
actually provide.

## VBA dependency policy

`xlflow new --plain` creates a dependency-free VBA scaffold. Before using any
`XlflowAssert`, `XlflowRuntime`, `XlflowUI`, or `XlflowDebug` API, inspect the actual
source and confirm that helper is installed. Missing helpers are a valid project
state. Do not add helper calls or install modules implicitly in standalone projects.
Use standard VBA and explicit arguments/return values; `Debug.Print` and ordinary
error handlers remain available. Helper-specific examples in the references apply
only when their helper is present. Obtain explicit project-owner authorization
before `xlflow module install` when adding runtime dependencies. `--plain` is only
a creation option, never a permanent restriction on later explicit installation.

## Scope Boundaries

- Use xlflow to discover current capabilities instead of preserving command
  history in this Skill. Deprecated behavior belongs in migration material and
  CLI diagnostics, not in agent instructions.
- Do not treat a command's progress display as evidence. Wait for its structured
  result, then use that result to choose the next safe action.
- Do not substitute a static review of VBA for import and behavioral proof.
- Do not use broad structural analysis mechanically for comments, formatting, or
  unrelated workbook styling.

## Dispatch to Specialized References

TextBox multiline/Enter/wrap/scroll and ComboBox drop-button settings are native
FormSpec properties; use their exact per-control contracts. ComboBox wire omission
means Never, so request Always with `showDropButtonWhen: 2`. Unbound lists/selection
and CommandButton caption alignment remain unsupported; never synthesize hidden
initialization VBA. File persistence tests do not establish fresh Excel acceptance.

For FormSpec authoring, start with [forms.md](references/forms.md), then load
[property guidance](references/forms-properties.md) and the generated
[property contract](references/forms-contract.md) before choosing control fields.
Use [complete examples](references/forms-examples.md) when creating a layout.

| Task or signal                                                                                                                                                                   | Load this reference                                       |
| -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------- |
| Writing tests, selecting tests, test metadata, hooks, or test failures                                                                                                           | [testing.md](references/testing.md)                       |
| Formula-driven behavior, defined names, or sheet-layout formulas                                                                                                                 | [formulas.md](references/formulas.md)                     |
| UserForm design, code-behind authority, inspection, snapshots, or rebuilds                                                                                                       | [forms.md](references/forms.md)                           |
| Template/blank artifact generation, pack topology or release-artifact verification                                                                                               | [pack.md](references/pack.md)                             |
| Dialogs, file pickers, headless UI, or interactive-vs-unattended behavior                                                                                                        | [xlflow-ui.md](references/xlflow-ui.md)                   |
| Runtime or compile diagnostics that do not identify the cause                                                                                                                    | [debugging.md](references/debugging.md)                   |
| Recovery-required state or uncertain workbook termination                                                                                                                        | [recovery.md](references/recovery.md)                     |
| Callers, callees, dependencies, refactors, blast radius, or affected tests                                                                                                       | [code-analysis.md](references/code-analysis.md)           |
| Approximate lookups, criteria strings, `Insert`/`Delete` and partial shifts, merged cells under a shift, mixed-type sorting, or `WorksheetFunction` versus VBA (`Round`, `Trim`) | [object-model-traps.md](references/object-model-traps.md) |

Use the reference before editing when its subject changes source authority,
safety, test selection, or the evidence needed to prove the task.

## Evidence of Completion

Report and preserve evidence that answers all of these questions:

- Which source and workbook state was authoritative, and which artifacts changed?
- Which xlflow validation and focused behavior checks passed?
- What observable workbook result proves the requested behavior when workbook
  state or appearance matters?
- Which broader verification covered the change and its structural impact?
- Was the verified workbook saved and the session stopped, or is a recovery or
  other user-owned follow-up still required?

Distinguish artifact generation from demonstrated VBA behavior. When execution
or visual acceptance is required, do not declare it complete from source review
or a successful pack alone. State any remaining compile, runtime, or visual gap.

## Updating an Installed Skill

The installed skill is a copy bundled with the xlflow binary. After upgrading
xlflow, review local customizations before replacing that copy, for example with
`xlflow skill install --agent codex --force --json`. Use the project's actual
provider (`agents`, `codex`, `claude`, `cursor`, or `gemini`) or explicit target.

## WSL execution selection

Linux, WSL and macOS use local file workflows by default; `/home` paths need no Windows installation.
For Windows Excel, use `xlflow push --wsl` and `xlflow run Main.Run --wsl`, or
`export XLFLOW_WSL=1` for a session loop. Use `--wsl=false` for a local override.
`--backend excel` alone never delegates. `push --wsl --backend file` runs the Windows file backend.
Install both CLIs and keep delegated projects under `/mnt/<drive>/...` with interop enabled.
`doctor --json` diagnoses local execution; `doctor --wsl --json` probes Windows Excel.
Delegation errors never fall back. File output is structurally validated, not VBE-compiled.

## Native macOS boundary

macOS 15+ arm64/amd64 uses the Linux-equivalent file backend. Use new/init/pull/push/pack, source analysis, LSP and source UserForm authoring locally. Do not call Excel-only run/test/session/live form commands or request --wsl/XLFLOW_WSL=1. Mac Excel does not enable automation. Close all workbook writers; Office owner-file absence is not proof of closure. Native Mac leases do not establish cross-host shared-volume exclusion or a Windows/WSL common namespace. File validation does not prove VBE compilation.
