# xlflow type db

Manage generated TypeLib databases used by the VBA LSP.

## Usage

```bash
xlflow type db status
xlflow type db init
xlflow type db refresh
xlflow type db refresh --library all
xlflow type db clean
xlflow type db apply-references --inventory references.json --config xlflow.toml --json
```

## Apply reviewed saved references

On macOS, `apply-references` is explicitly unsupported, even for ACL-free files:
Pure Go cannot verify the required file security. Run `xlflow inspect references
--path build/Book.xlsm --json` without `--out`, manage stdout privately, and
manually edit the existing configuration from its reviewed TOML preview.
`--replace-semantic` does not bypass the refusal. The workflow below applies to
Windows/Linux.

This local, pure-Go operation changes semantic scope without importing TypeLib
metadata. First run `xlflow inspect references --path build/Book.xlsm --out
references.json` and review the complete separate inventory. Explicitly add
`--json` for full stdout evidence and the TOML preview; manage that sensitive
output privately. Successful inspection emits a nonsensitive reference summary;
failure diagnostics and other warnings may include paths, so keep diagnostic
captures private even without JSON. Then run the
`apply-references` example above. Use the separate JSON file, not the CLI envelope.
The command reparses its raw reference bytes and rejects inconsistent edits.
It does not reopen the workbook or dereference reference paths.

`--inventory` is required. `--config` defaults to the existing `xlflow.toml` in
the current directory. Existing authored semantic settings cause a conflict;
`--replace-semantic` explicitly replaces that whole selection after review.
Other settings, comments and line endings are preserved. Unsupported alternate
semantic table layouts fail with guidance to apply the preview manually.
Publication refuses observed concurrent configuration edits. Restart the
language server after changing semantic configuration.

Only exact named REGISTERED identities with positive captured major versions
are selected. Unknown/unsupported groups and captured major zero are excluded
with warnings; an empty candidate is refused. `references_complete` stays
`false`, and neither installation nor host completeness is established. The
command never imports metadata or calls Excel/COM/registry/network, including
with an empty TypeDB cache. Manual authored major zero remains supported.
Automatic new/init/template application and live CONTROL/effective identity
mapping remain outside this bounded workflow.

## Options

| Option      | Description                                                                                                       | Default             |
| ----------- | ----------------------------------------------------------------------------------------------------------------- | ------------------- |
| `--dir`     | Override the generated type DB directory.                                                                         | `~/.xlflow/typelib` |
| `--library` | TypeLib library to import. Repeat, comma-separated, or use `all` for every known library present on this machine. | `excel`             |
| `--force`   | Deprecated compatibility flag; `refresh` always regenerates.                                                      | `false`             |

`status` reports manifest presence, the TypeDB catalog revision, generated files, library LIBID/version metadata, stale state, and the LSP database search order. The manifest's `generator_version` is informational; catalog revision changes control automatic regeneration.

`init` generates the database only when it does not already exist. `refresh` always regenerates the generated database, so it is the one-command equivalent of `clean` followed by `init`. `clean` deletes the generated database directory.

The default manual importer target is Excel. Use `--library all` to generate databases for every known library present on the machine, including Office, MSForms, Scripting, ADODB, VBIDE, Outlook, DAO/ACE DAO, MSXML, WinHTTP, Word, PowerPoint, Access, Windows Script Host, WMI Scripting, and VBScript RegExp. Direct keys for the expanded catalog are `dao`, `msxml`, `winhttp`, `word`, `powerpoint`, `access`, `wsh`, `wmi`, and `vbscript-regexp`. DAO prefers ACE DAO and falls back to DAO 3.6. Missing known libraries are skipped during `all`; arbitrary registered TypeLibs are not imported. Generated entries include TypeLib-derived ProgID mappings when registry metadata can be matched to TypeLib CoClass GUIDs, so the LSP can infer common late-bound expressions such as `CreateObject("Excel.Application")`, `CreateObject("Scripting.FileSystemObject")`, `CreateObject("ADODB.Connection")`, and `CreateObject("Outlook.Application")`.

Generated entries are loaded by `xlflow lsp` when present. Missing or stale databases are automatically reconciled against the supported catalog on LSP startup; failures do not prevent fallback to the embedded built-in database.

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow type db` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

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
