# xlflow session

Keep Excel and the configured workbook open across repeated commands.

## Usage

```bash
xlflow session start
xlflow session attach
xlflow session status
xlflow session stop [--discard]
```

## Options and Arguments

| Option / argument | Description                                                        | Default |
| ----------------- | ------------------------------------------------------------------ | ------- |
| `start`           | Open and register the managed workbook session.                    | -       |
| `attach`          | Adopt the already-open configured workbook as an external session. | -       |
| `status`          | Show whether the session is running and dirty.                     | -       |
| `stop`            | Close a managed session, or detach an external session.            | -       |
| `--discard`       | Stop a managed recovery session without saving unsafe state.       | false   |
| `--json`          | Return machine-readable session state.                             | false   |

## Examples

```bash
xlflow session start --json
xlflow session attach --json
xlflow session status --json
xlflow session stop --json
xlflow session stop --discard --json
```

## Notes

::: tip
Use sessions for fast AI-agent loops: `push --session --no-save`, `run --session`, inspect results, then `save --session`.
:::

::: tip
When the workbook is already open in Excel, use `xlflow session attach` instead of `session start` so xlflow commands operate on the workbook you are viewing.
:::

::: warning
A dirty session may report `save_required`. That warning means disk does not yet contain the live workbook changes.
:::

`session start` creates a managed session owned by xlflow. `session attach` creates an external session for a workbook that was opened by a user. `session stop` closes and quits managed sessions, but only detaches external sessions; it does not close Excel.

`session` uses the `.NET` bridge on Windows in `auto` mode for `start`, `attach`, `status`, `save`, and `stop`.

In a regular `session status` result, `session.running` means xlflow reached
Excel through the session record. `session.workbook_open` means the configured
workbook was found in that Excel instance. `session.active` requires both.
`session.save_required` signals that the live workbook needs to be saved.

When `coordination.recovery_required` is true, xlflow cannot safely save the
live workbook. Plain `session stop` and `save` are blocked. For a managed
session, use `session stop --discard`; xlflow closes without saving and clears
recovery only after confirming the owned Excel process ended. For an external
session, `--discard` only detaches xlflow metadata and does not close the
user-owned workbook or clear recovery.

## JSON Output Example

Successful `--json` output uses the xlflow envelope plus command-specific fields.

```json
{
  "status": "ok",
  "command": "session",
  "session": {
    "active": true,
    "running": true,
    "workbook_open": null,
    "dirty": null,
    "save_required": false,
    "source_of_truth": "uncertain",
    "discard_required": true
  },
  "coordination": {
    "busy": false,
    "recovery_required": true,
    "recovery": {
      "reason": "vba_may_still_be_running",
      "operation": "run",
      "recorded_at": "2026-07-16T09:30:00Z",
      "excel_pid": 23456
    }
  }
}
```

`coordination` is a point-in-time observation taken when `session status`
starts. `busy` means the OS workbook lock is currently owned;
`recovery_required` means a persisted quarantine blocks unsafe work even if the
lock is free. Both may briefly be true. A busy workbook may omit owner fields
when current metadata is unavailable. During recovery, status avoids unsafe
workbook COM calls and reports live fields such as `dirty` as unknown,
`source_of_truth: "uncertain"`, and `discard_required: true`. The observation
can change before the response is returned and does not replace the CLI lock
and recovery check performed by later workbook commands. If coordination cannot
be observed, status remains available and returns warning
`coordination_status_unavailable` instead.

## Related

- [push](./push)
- [run](./run)
- [save](./save)
- [recovery](./recovery)

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow session` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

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
