# Sync source, a saved workbook, and live Excel

To set up a project from a saved `.xlsm`, use
`xlflow docs show linux-saved-workbook` on Linux (including WSL) and macOS or
`xlflow docs show start-project` on Windows or WSL with `--wsl`.
Live sessions require Windows Excel, directly or through WSL delegation.

Run `xlflow status --json` first. Identify the configured saved workbook, the
source tree, and whether a matching live Excel session holds newer changes.
If both sides contain edits, preserve and review them before choosing a
direction. `xlflow diff before.xlsm after.xlsm --json` compares saved snapshots
without Excel. Add `--vba-before` and `--vba-after` for exported source trees.
Diff does not inspect unsaved Excel state or reconcile changes.

## Workbook edits to keep

- When the saved `.xlsm` is authoritative, run
  `xlflow pull --backend file --json`. It reads disk without Excel and writes
  managed source. It ignores unsaved live state and requires sidecar code mode
  for supported UserForms. Review the reported backend and source changes.
- Plain `xlflow pull --json` selects a backend dynamically. Use an explicit
  backend when the choice of authority matters. Formula snapshots requested
  with `--formulas` come from the saved file even when VBA comes from a session.
- For unsaved VBA edits in the live workbook, use the matching xlflow session.
  If it is already open in Excel, use `xlflow session attach --help` to select
  that workbook. Then run `xlflow pull --backend excel --session --json`.
  Review the exported source diff. Pull does not save the workbook, and
  unsaved worksheet changes still require a separate save decision.

## Source edits to keep

- To update a closed, supported saved `.xlsm` in place without Excel, run
  `xlflow push --backend file --json`. Linux (including WSL) and macOS selects this backend
  when you omit `--backend`. Check the configured path in `status` first and
  verify the reported `target.path` and backup afterward. File push rejects
  `--session` and `--no-save`. To publish a separate artifact and keep the
  configured workbook unchanged, use `xlflow docs show release-artifacts`.
- Before the following Excel session loop on WSL, run `export XLFLOW_WSL=1`
  so start, push, checks, save and stop all run on Windows.
- On Windows and WSL with opt-in enabled, `push` defaults to the Excel backend. For iteration,
  run `xlflow session start --json` for a closed workbook or reuse the matching
  session. Validate source, then run `xlflow push --fast --session --no-save --json`.
  This imports into live Excel and leaves the saved workbook unchanged.
  Review imported components and run focused live checks before saving.

## Finish a session deliberately

Use `xlflow session status --json` to inspect the session. Run
`xlflow save --session --json` only when the verified live changes should
become the saved workbook. Stop the session after saving, or deliberately
discard a managed session's unsaved changes with
`xlflow session stop --discard --json` when authorized. A normal stop refuses
to close a managed dirty workbook. Follow the recovery guide if recovery is
required.

For syntax, run `xlflow pull --help`, `xlflow push --help`, `xlflow diff --help`,
`xlflow session --help`, or `xlflow save --help`. For execution metadata, run
`xlflow capabilities --json`.

## WSL execution selection

Linux, WSL and macOS use local file workflows by default; `/home` paths need no Windows installation.
For Windows Excel, use `xlflow push --wsl` and `xlflow run Main.Run --wsl`, or
`export XLFLOW_WSL=1` for a session loop. Use `--wsl=false` for a local override.
`--backend excel` alone never delegates. `push --wsl --backend file` runs the Windows file backend.
Install both CLIs and keep delegated projects under `/mnt/<drive>/...` with interop enabled.
`doctor --json` diagnoses local execution; `doctor --wsl --json` probes Windows Excel.
Delegation errors never fall back. File output is structurally validated, not VBE-compiled.
