# Start a project and check its state

Use a new directory for each project.

Use `xlflow new Standalone --plain --json` for VBA without bundled xlflow
runtime dependencies. This keeps `Main.Run` (standard VBA `Debug.Print`), document
modules, directories and configuration, and omits helper-dependent samples/tests.
Lint, formatting, analysis, LSP, sync, build and pack remain available within their
normal platform/backend limits. `--plain` is a creation option only; no mode is
stored. Later `xlflow module install` explicitly adds helpers. Ordinary pull,
push, build and pack do not install missing helpers. Helper-specific examples and
`generate test` require their helpers; inspect source before using them.
From WSL, `xlflow new Standalone --plain --wsl` forwards the creation option to
Windows Excel. Native Linux/macOS use file generation, with no Excel validation.

## Linux (including WSL) and macOS

For a new project, run `xlflow new Example --json` in an empty directory.
It creates `xlflow.toml`, UTF-8 VBA source, and `build/Example.xlsm` with
the scaffold VBA embedded. Omit the name for `Book.xlsm`. The VBA project
code page defaults to 1252. Use `--code-page 932` for Japanese VBA text.

```sh
xlflow module new Greeting --type standard --json
# Edit src/modules/Greeting.bas.
xlflow lint --json
xlflow push --backend file --json
xlflow pack --blank --out Deliverable.xlsm --json
```

File push updates the work copy. Blank pack produces a separate workbook
with the fixed ThisWorkbook and Sheet1 layout. If you supply document modules
manually, their filenames identify them. Use `src/workbook/ThisWorkbook.bas`
and `src/workbook/Sheet1.bas`. To inspect the embedded code, run
`xlflow init /path/to/Deliverable.xlsm --json` in another empty directory.
Compile and run the macros separately in Windows desktop Excel.

For an existing supported `.xlsm`, save and close it in Excel, then run
`xlflow init Existing.xlsm --json` in a fresh project directory. It leaves
the input unchanged, copies it under `build/`, and extracts VBA into `src/`.
See `xlflow docs show linux-saved-workbook` for this workflow.

## Windows Excel or WSL with Windows delegation

Use desktop Excel, the xlflow bridge, and Trust Center access to the VBA
project object model:

- Run `xlflow new --no-update-check --json` for a new workbook. It creates a
  macro-enabled workbook in `build/`, an `xlflow.toml` configuration, and a
  source tree with scaffold VBA.
- Run `xlflow init path/to/Existing.xlsm --no-update-check --json` to bring an
  existing workbook into source control. It copies the saved input workbook
  into the project and bootstraps its VBA export. Verify the copy path in the
  result and review the exported source. The input workbook remains separate.
  The default UserForm code authority is sidecar code.

Run `xlflow status --json` in the project to identify the configured workbook,
source tree, and any live session or recovery warning. This is an orientation
step before choosing the authoritative copy. It does not save, synchronize, or
prove that a macro will run.

Run `xlflow doctor --json` when an operation needs Windows Excel automation.
Check the reported Excel, COM, and VBIDE access results before proceeding.
For work confined to source analysis or supported saved-file operations, check
the applicable guide for Excel-free paths.

For syntax, run `xlflow new --help`, `xlflow init --help`, `xlflow status --help`,
or `xlflow doctor --help`. For execution metadata, run
`xlflow capabilities --json`.

## WSL execution selection

Linux, WSL and macOS use local file workflows by default; `/home` paths need no Windows installation.
For Windows Excel, use `xlflow push --wsl` and `xlflow run Main.Run --wsl`, or
`export XLFLOW_WSL=1` for a session loop. Use `--wsl=false` for a local override.
`--backend excel` alone never delegates. `push --wsl --backend file` runs the Windows file backend.
Install both CLIs and keep delegated projects under `/mnt/<drive>/...` with interop enabled.
`doctor --json` diagnoses local execution; `doctor --wsl --json` probes Windows Excel.
Delegation errors never fall back. File output is structurally validated, not VBE-compiled.
