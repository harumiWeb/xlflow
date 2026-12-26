# xlflow inspect

Inspect saved workbook state or UserForm state.

## Usage

On macOS, saved-reference inventory and TOML preview are available on stdout
with `xlflow inspect references --path build/Book.xlsm --json`. `--out` and
`type db apply-references` are explicitly unsupported because Pure Go cannot
verify their ACL protection. Manage stdout privately and edit the existing
configuration manually after review. The file-export example below is for
Windows/Linux.

```bash
xlflow inspect workbook
xlflow inspect references --path build/Book.xlsm --out references.json
xlflow inspect sheets
xlflow inspect range --sheet <sheet> --address <range>
xlflow inspect range --sheet <sheet> --address <range> --session
xlflow inspect form <name> [--runtime|--designer|--both]
xlflow inspect calls [--path <dir-or-file>] [--from <module-or-procedure>] [--to <name>]
xlflow inspect symbols [--path <dir-or-file>] [--include-private] [--include-labels] [--module <name>]
xlflow inspect form-positive --manifest pair.json --query hover|completion --position <line:character>
```

## Options and Arguments

| Option / argument                 | Description                                                                             | Default                  |
| --------------------------------- | --------------------------------------------------------------------------------------- | ------------------------ |
| `workbook`                        | Return workbook-level metadata.                                                         | -                        |
| `sheets`                          | List worksheets.                                                                        | -                        |
| `range`                           | Read a worksheet range.                                                                 | -                        |
| `used-range`                      | Read a worksheet used range.                                                            | -                        |
| `cell`                            | Read one cell.                                                                          | -                        |
| `form <name>`                     | Inspect UserForm state.                                                                 | -                        |
| `calls`                           | Inspect exported VBA source call sites.                                                 | -                        |
| `symbols`                         | Inspect exported VBA source symbols.                                                    | -                        |
| `--sheet <name>`                  | Worksheet for sheet-scoped inspection.                                                  | -                        |
| `--address <range>`               | A1 address for range or cell inspection.                                                | -                        |
| `--max-rows <n>`                  | Limit rows returned by range or used-range inspection.                                  | 100                      |
| `--max-cols <n>`                  | Limit columns returned by range or used-range inspection.                               | 30                       |
| `--session`                       | Inspect the live workbook in the managed xlflow session.                                | false                    |
| `--runtime / --designer / --both` | Choose UserForm inspection mode.                                                        | runtime                  |
| `--path <dir-or-file>`            | Source path for `inspect calls` or `inspect symbols`.                                   | configured `[src]` roots |
| `--from <module-or-procedure>`    | Filter `inspect calls` to one caller module or procedure.                               | -                        |
| `--to <name>`                     | Filter `inspect calls` to one callee text or name.                                      | -                        |
| `--include-members`               | Compatibility flag for `inspect calls`; members are included by default.                | false                    |
| `--include-builtins`              | Compatibility flag for `inspect calls`; built-in-looking calls are included by default. | false                    |
| `--include-private`               | Include private and local symbols.                                                      | false                    |
| `--include-labels`                | Include labels and numeric line labels.                                                 | false                    |
| `--module <name>`                 | Filter `inspect symbols` to one module.                                                 | -                        |

## Examples

```bash
xlflow inspect workbook --json
xlflow inspect range --sheet Result --address A1:F20 --json
xlflow inspect range --sheet Result --address A1:F20 --session --include-style --json
xlflow inspect form CalendarForm --both --json
xlflow --wait --wait-timeout 15s inspect form CalendarForm --designer --json
xlflow inspect calls --json
xlflow inspect calls --from Main.Run --to BuildReport
xlflow inspect symbols --json
xlflow inspect symbols --path src/modules --include-private
```

## Notes

`inspect references` reads saved VBA reference groups with pure Go on every
platform. `--path` defaults to the configured workbook; an explicit path needs
no project. It returns ordered REGISTERED/PROJECT/ORIGINAL/CONTROL information,
raw bytes, unknown reasons and an existing-schema semantic TOML preview when
explicit JSON stdout is selected. On successful inspection, the default
reference-summary text shows only nonsensitive counts/status and guidance,
with no reference names, identities, paths, raw
bytes, preview or free-form reference warnings.
Failure diagnostics and other warnings may include filesystem paths, including
workbook or output paths. Keep stdout/stderr diagnostic captures private even
without `--json`; the summary policy does not redact every command diagnostic.
`--out` writes separate review JSON to a **new** file; existing files are refused.
It retains the full inventory without enabling detailed stdout. Use `--json`
or `--format json` deliberately for full stdout evidence and the TOML preview;
manage that output and terminal/CI captures privately.
Use text or JSON (`--format json` or `--json`); Markdown and live sessions are
unsupported for this subcommand. No Excel, registry, library loading or network
is used, and reference paths are never followed.

Saved inventory is always incomplete. Stored identity/version is separate from
unknown effective identity and unknown broken/installed status. Missing implicit
VBA/Excel references are not inserted, Office wire 2.0 is not rewritten to 2.8,
and CONTROL/PROJECT groups do not become ordinary registered references.
Review the output before the separate
[`type db apply-references`](./type-db#apply-reviewed-saved-references) operation.
Generate a fresh inventory after changing the saved artifact. The review file
contains stored paths and may include private information.

::: warning
Most `inspect` commands read the saved workbook by default. Add `--session` when you need the live workbook state that is still open and unsaved in Excel.
:::

`inspect calls` and `inspect symbols` are source-only. They parse exported `.bas`, `.cls`, and `.frm` files with tree-sitter-vba and do not open Excel.

`inspect form` is a conservative Designer operation and shares the configured
workbook lock with execution, synchronization, and other UserForm commands. It
returns `workbook_busy` before Excel/VBIDE starts, or accepts global `--wait` for
a bounded acquisition wait. The lock remains the final authority even if a
preceding `session status` observation appeared idle.

`inspect calls` reports syntax-level call sites with caller module/procedure context, callee text, argument count, named arguments, source range, parse recovery state, and conservative resolution status. It does not perform full VBA name binding, COM type-library resolution, host object model inference, overload resolution, or dynamic dispatch resolution.

Human output groups calls by source file and caller:

```text
src/modules/Main.bas
Main.Run
  -> App.RunCore                  src/modules/Main.bas:5
```

> [!IMPORTANT]
> Runtime UserForm inspection may execute initializer code on a temporary workbook copy.

## JSON Output Examples

Successful `--json` output uses the xlflow envelope plus command-specific fields.

### Calls

```json
{
  "status": "ok",
  "command": "inspect",
  "inspect": {
    "target": "calls",
    "source": "tree_sitter_vba",
    "root": "src",
    "calls": [
      {
        "file": "src/modules/Main.bas",
        "module": "Main",
        "caller": {
          "name": "Run",
          "kind": "sub",
          "qualifiedName": "Main.Run"
        },
        "callee": {
          "text": "App.RunCore",
          "baseName": "RunCore",
          "receiver": "App",
          "member": "RunCore"
        },
        "arguments": {
          "count": 1,
          "named": []
        },
        "range": {
          "startLine": 5,
          "startColumn": 5,
          "endLine": 5,
          "endColumn": 29
        },
        "parse": {
          "hasError": false,
          "hasMissing": false
        },
        "resolution": {
          "status": "matched",
          "candidates": [
            {
              "qualifiedName": "App.RunCore",
              "kind": "sub",
              "file": "src/modules/App.bas",
              "line": 4
            }
          ]
        }
      }
    ],
    "summary": {
      "files": 16,
      "calls": 799,
      "matched": 374,
      "unresolved": 132,
      "ambiguous": 27,
      "external": 12,
      "builtinLike": 205,
      "memberCalls": 49,
      "parseErrors": 0,
      "missingNodes": 0
    }
  }
}
```

### Symbols

```json
{
  "status": "ok",
  "command": "inspect",
  "inspect": {
    "target": "symbols",
    "source": "tree_sitter_vba",
    "root": "src",
    "files": [
      {
        "path": "src/modules/Main.bas",
        "moduleName": "Main",
        "moduleKind": "standard",
        "parse": { "hasError": false, "hasMissing": false },
        "symbols": [
          {
            "name": "Run",
            "kind": "sub",
            "module": "Main",
            "file": "src/modules/Main.bas",
            "startLine": 4,
            "startColumn": 1
          }
        ]
      }
    ],
    "summary": { "files": 1, "symbols": 1, "parseErrors": 0, "missingNodes": 0 }
  }
}
```

## Explicit saved UserForm positive queries

`inspect form-positive` returns JSON hover or completion from one explicitly
owned saved code/Designer pair. Run it in a configured project. A manifest such
as `pair.json` has exactly these fields (replace both placeholders with the
SHA256 of the exact UTF-8-without-BOM file bytes):

```json
{
  "schemaVersion": 1,
  "component": "CustomerForm",
  "assertion": "explicit-owned-pair",
  "code": "src/forms/code/CustomerForm.bas",
  "designer": "src/forms/CustomerForm.frm",
  "codeSHA256": "<64 hexadecimal digits>",
  "designerSHA256": "<64 hexadecimal digits>"
}
```

```sh
xlflow inspect form-positive --manifest pair.json --query hover --position 3:20
xlflow inspect form-positive --manifest pair.json --query completion --position 3:20
```

Paths, including the manifest argument, are canonical slash-separated paths
relative to the current project root. Code must already be eligible as form
code in the configured source inventory; Designer must be inside the configured
forms root. The assertion explicitly selects their relationship, not their
basenames. There is no discovery, implicit manifest, symlink following or pin
refresh. Unknown/duplicate fields, unsupported versions, collisions, stale
hashes and incomplete/conditional source fail closed.

Each request opens the explicit project directory once with Go's
[`os.OpenRoot` / `os.Root`](https://pkg.go.dev/os@go1.26.12#Root) and reads the
three relative inputs through that root. File handles close after each read;
the root closes before the query proceeds. Open, stat, read and close failures
use the existing input-error envelope, without a legacy path-opening fallback.
Static symlink/alias and regular-file/identity checks remain in place. Root
containment does not make the static no-symlink checks atomic.

On Windows and Unix, the standard API anchors operations to a directory handle,
including when the directory is renamed. If the project directory is renamed
during a request, the retained pathname checks may reject the request even
though rooted file operations still reference the opened directory.
Windows also rejects reserved device
names. Unix opens retain `O_NONBLOCK` so FIFO opening does not wait for a writer
before descriptor rejection. Other targets (including JavaScript, Plan 9 and
WASI) return an explicit unsupported input error. JavaScript cannot provide the
documented containment guarantee, and JavaScript/Plan 9 do not track directory
renames. These API guarantees do not exclude mount boundaries, Linux bind
mounts, `/proc` or device files, and do not bound all filesystem I/O. They are
not a filesystem sandbox or native form/compiler evidence.

Input coordinates are 1-based line/UTF-16 character. JSON `inspect` contains
`target="form-positive"`, `schemaVersion=1`, `query`, the validated `manifest`,
`revision`, a 0-based `position`, `hover` and `completions`. Nested A1 fields
retain names such as `Contents`, `Range`, `Label`, `Detail` and `ReplaceRange`;
all returned ranges are 0-based UTF-16. Unknown is successful null hover/empty
completion, not a missing-control diagnostic. Embedded metadata is partial.

Only Me direct and complete literal Controls receivers gain supplied control
facts. False/missing predeclared attributes do not add default-instance rights;
bare, alias, relative With and computed receivers gain no new authority. The
command always writes JSON (`--format json` is optional). Invalid setup uses
`form_positive_input_invalid`/exit 2; invalid source encoding retains
`source_encoding_invalid`/exit 1, and missing/invalid project config retains
`config_error`/exit 2. Unexpected metadata/query failures exit 3.

Every invocation creates and closes its own immutable snapshot. Later disk
changes require a new invocation and reviewed pins. Ordinary lint/analyze and
LSP are unchanged; there is no unsaved-buffer, canonical FormSpec, workbook,
generated-cache or COM acquisition.

Flag/argument and preflight failures also use JSON without an explicit `--json`
flag. Invalid UTF-8 in the manifest is rejected before strings become paths;
valid Unicode filenames remain supported. Ordinary commands and help keep their
existing output defaults.

Only controls declared in the `.frm` text are read. A control stored only in the
paired `.frx` returns the same unknown result. GUID-root recognition does not
load the binary control stream or prove native form/compiler behavior.

## Related

- [export-image](./export-image)
- [list](./list)
- [JSON output](../reference/json-output)

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow inspect` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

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
