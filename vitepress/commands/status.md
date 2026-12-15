# xlflow status

Show project, source, workbook, and session state in one read-only command.

## Usage

```bash
xlflow status
xlflow status --json
```

## Options and Arguments

| Option / argument | Description                    | Default |
| ----------------- | ------------------------------ | ------- |
| `--json`          | Return machine-readable state. | false   |

## Examples

```bash
xlflow status --json
```

## Notes

::: tip
Use `status` before editing to confirm whether the saved workbook, live session, and source files are in sync. On WSL, pass `--wsl` or set `XLFLOW_WSL=1` to inspect a Windows live session. Without opt-in, status runs locally and does not report that Windows session.
:::

::: tip
AI agents should prefer `xlflow status --json` before pushing or running to avoid working against stale workbook state.
:::

::: warning
`src_newer_than_workbook` is a heuristic based on file modification times. Clock skew or manual copies can cause false results.
:::

On Windows or delegated WSL execution, outside recovery the session fields use the same probes as
[session status](./session). `session.running` indicates a reachable Excel session and
`session.workbook_open` indicates that the configured workbook was found in
that Excel instance. When both are true, `session.active` is true. Use
`session.save_required` to check whether an active workbook needs to be saved.

`status` also distinguishes current lock ownership from recovery quarantine.
`busy: true` means another xlflow operation owns the operating-system workbook
lock. `recovery_required: true` means Excel-side completion is uncertain and
unsafe workbook commands remain blocked even when `busy` is false.

On local Linux/WSL/macOS, no Windows session is probed: `session.unprobed` is true,
the session booleans and `state.workbook_saved` are null even outside recovery.
Treat null as unknown. `--wsl=false` forces this local view despite an environment
opt-in; use `status --wsl` for Windows session state.

Local output includes:

```json
{
  "session": {
    "unprobed": true,
    "active": null,
    "dirty": null,
    "running": null,
    "workbook_open": null,
    "save_required": null,
    "live_newer_than_disk": null,
    "source_of_truth": "unprobed"
  },
  "state": { "workbook_saved": null, "source_of_truth": "unprobed" }
}
```

## JSON Output Example (Windows / delegated WSL)

```json
{
  "status": "ok",
  "command": "status",
  "project": {
    "root": ".",
    "workbook_path": "build/Book.xlsm",
    "src_paths": ["src/modules", "src/classes", "src/forms", "src/workbook"],
    "project_name": "sample"
  },
  "session": {
    "active": false,
    "workbook_path": "build/Book.xlsm",
    "workbook_name": "Book.xlsm",
    "dirty": false,
    "running": false,
    "workbook_open": false,
    "metadata": null,
    "save_required": false,
    "live_newer_than_disk": false,
    "source_of_truth": "saved_workbook"
  },
  "coordination": {
    "busy": false,
    "recovery_required": false
  },
  "state": {
    "src_newer_than_workbook": false,
    "live_session_newer_than_disk": false,
    "workbook_saved": true,
    "source_of_truth": "saved_workbook",
    "workbook_last_modified_at": "2026-05-23T10:00:00Z",
    "latest_source_modified_at": "2026-05-22T10:00:00Z"
  },
  "warnings": [],
  "hints": [],
  "error": null,
  "logs": ["status reported"]
}
```

While recovery is required, `status` does not call unsafe workbook COM APIs. It
reports `session.dirty: null`, `session.source_of_truth: "uncertain"`,
`session.discard_required: true`, `state.workbook_saved: null`, and recovery
details under `coordination.recovery`. Use [recovery](./recovery) to choose a
safe clearing path.

On Windows or delegated WSL execution, outside recovery `state.workbook_saved` is false when an active session
requires saving and true otherwise. `state.workbook_last_modified_at` reports the
saved file's timestamp when the file exists.

If recovery metadata cannot be read safely, `status` sets
`coordination.recovery_check_failed: true`, keeps `busy` /
`recovery_required` and `state.workbook_saved` unknown (`null`), and reports
the source of truth as uncertain.

## Related

- [session](./session)
- [inspect](./inspect)
- [push](./push)
- [save](./save)
- [recovery](./recovery)

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow status` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

## Prerequisites

Check the project configuration and run `xlflow doctor --wsl=false --json` before local workbook-backed operations. For Windows execution from WSL, use `xlflow doctor --wsl --json` to check Windows Excel and the bridge before delegated commands. Source and supported saved-file workflows run locally on Linux, WSL and macOS without Excel. Live Excel commands require Windows Excel and VBIDE; WSL delegation requires `--wsl` or `XLFLOW_WSL=1`. Use `--wsl=false` for a local override.

## What this command reads and changes

The command reads the inputs and configuration described in its syntax and examples. Treat source files, the saved workbook, and a live session as separate states; add `--session` when the live workbook is authoritative. Any mutation is reversible only when a backup or explicit session save boundary exists.

## Effect on source-of-truth state

Use `xlflow status --json` before and after the command. A source edit normally requires `push`; a workbook edit normally requires `pull`; a dirty live session requires `save --session` or an intentional discard.

## Common workflows

Combine this command with the relevant [source/workbook/session workflow](../concepts/workbook-session-source), and use `--json` in scripts and agent loops.

## Common failures

Read the structured `error.code`, exit code, and recovery metadata instead of scraping terminal text. The [symptom-oriented troubleshooting guide](../help/troubleshooting) maps installation, execution, session, VS Code, and WSL failures to recovery steps.
