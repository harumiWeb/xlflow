# xlflow check

Run lint, analyze, and doctor as a combined preflight.

## Usage

```bash
xlflow check
```

## Options and Arguments

| Option / argument | Description               | Default |
| ----------------- | ------------------------- | ------- |
| `--json`          | Return a combined report. | false   |

## Examples

```bash
xlflow check
```

## Notes

::: tip
Use `check --json` as the default preflight before agent-driven `push` and `run` workflows.
:::

> [!IMPORTANT]
> `check` reports each phase independently, so read the phase list even when the combined status is failure.

## JSON Output Example

Successful `--json` output uses the xlflow envelope plus command-specific fields.

```json
{
  "status": "error",
  "command": "check",
  "phases": [
    { "name": "lint", "status": "ok" },
    { "name": "analyze", "status": "error" },
    { "name": "doctor", "status": "ok" }
  ]
}
```

## Related

- [lint](./lint)
- [analyze](./analyze)
- [doctor](./doctor)

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow check` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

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
