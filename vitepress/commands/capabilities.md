# xlflow capabilities

Show machine-readable command coordination and safety metadata for integrations.

```bash
xlflow capabilities --json
```

Use this before an agent or editor invokes workbook-backed operations. The response describes supported commands, session/recovery requirements, and coordination behavior without opening Excel.

## Common failures

Invalid global options return the normal CLI argument error. If metadata is unavailable, use the command's own `--help` output and treat unknown safety state as unsafe.

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow capabilities` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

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

## Linux, WSL and macOS diagnostics

Native macOS 15+ arm64/amd64 selects file execution. `diagnostics.host.arch`
reports the CLI architecture; `execution.default_backend`, `available_backends`,
`native_excel_available` and `windows_delegation_supported` separate local
features from Windows automation. Mac native Excel and Windows delegation are
unsupported. An absent COM runtime is normal for local doctor.

Linux (including WSL) and macOS default to the local file backend. Local `doctor` does not
probe Windows or require interop. `diagnostics.host` identifies the environment;
`diagnostics.execution` reports `target`, `backend`, `wsl_requested`, `interop_probed`,
`interop_available`, and `unavailable_reason`. `interop_available: null` with
`interop_probed: false` means unprobed, not unavailable. `doctor --wsl --json`
probes Windows Excel and retains existing `host`, `windows`, and `path_translation` fields.
`capabilities` describes the local command surface; its request field can be true while
the source-only capabilities command itself remains local.
