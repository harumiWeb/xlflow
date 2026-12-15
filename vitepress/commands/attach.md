# xlflow attach

Validate that the active Excel workbook matches the configured workbook.

::: warning Deprecated
`xlflow attach --active` is deprecated. Use `xlflow session attach` when you want xlflow commands to operate on an already-open workbook.
:::

## Usage

```bash
xlflow attach --active
```

## Options and Arguments

| Option / argument | Description                                     | Default  |
| ----------------- | ----------------------------------------------- | -------- |
| `--active`        | Inspect the currently active workbook in Excel. | required |
| `--json`          | Emit a machine-readable match result.           | false    |

## Examples

```bash
xlflow attach --active
xlflow attach --active --json
```

## Notes

> [!IMPORTANT]
> `attach` is a legacy safety check. It does not import source, change workbook state, or create a session for later commands.

`attach` uses the `.NET` bridge on Windows in `auto` mode.

::: tip
Use `xlflow session attach` before manual Excel work when you want `push`, `pull`, `run`, `inspect`, or `save` to target the workbook that is already open.
:::

## JSON Output Example

Successful `--json` output uses the xlflow envelope plus command-specific fields.

```json
{
  "status": "ok",
  "command": "attach",
  "active_workbook": "Book.xlsm",
  "matches_config": true
}
```

## Related

- [session](./session)
- [doctor](./doctor)

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow attach` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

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
