# Sync source, a saved workbook, and live Excel

Run `xlflow status --json` first. Identify the configured saved workbook, the
source tree, and whether a matching live Excel session holds newer changes.
If both sides contain edits, preserve and review them before choosing a
direction. `xlflow diff before.xlsm after.xlsm --json` compares saved snapshots
without Excel. Add `--vba-before` and `--vba-after` for exported source trees.
Diff does not inspect unsaved Excel state or reconcile changes.

## Workbook edits to keep

- For unsaved VBA edits in the live workbook, use the matching xlflow session.
  If it is already open in Excel, use `xlflow session attach --help` to select
  that workbook. Then run `xlflow pull --backend excel --session --json`.
  Review the exported source diff. Pull does not save the workbook, and
  unsaved worksheet changes still require a separate save decision.
- When the saved `.xlsm` is authoritative, run
  `xlflow pull --backend file --json`. It reads disk without Excel and writes
  managed source. It ignores unsaved live state and requires sidecar code mode
  for supported UserForms. Review the reported backend and source changes.
- Plain `xlflow pull --json` selects a backend dynamically. Use an explicit
  backend when the choice of authority matters. Formula snapshots requested
  with `--formulas` come from the saved file even when VBA comes from a session.

## Source edits to keep

- For an iterative Windows Excel/VBIDE workflow, run `xlflow session start --json`
  for a closed workbook or reuse the matching existing session. Validate source,
  then run `xlflow push --fast --session --no-save --json`. This imports into
  live Excel and leaves the saved workbook unchanged. Review imported components
  and run the focused live checks before deciding to save. The default push
  backend is Excel and normally saves the import unless you choose the session
  no-save path.
- To update a closed, supported saved `.xlsm` in place without Excel, run
  `xlflow push --backend file --json`. Check workbook ownership and backup
  policy first. This replaces the configured saved file and cannot target a
  live session. Verify the reported output and backup. For a separate artifact,
  use `xlflow docs show release-artifacts`.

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
