# Format and validate VBA source

Start in the configured project with the source tree you intend to change.
These checks help before a push or release build.

1. Run `xlflow fmt --diff` to preview source formatting, `xlflow fmt --write`
   to apply it, or `xlflow fmt --check` to check formatting without writing.
   Review the source diff after writing.
2. Run `xlflow lint --json` for source diagnostics and
   `xlflow analyze --json` for project-aware findings such as runtime risks.
   Inspect diagnostics and warnings for incomplete analysis. Use
   `xlflow rules --json` to look up a rule's metadata.
3. For a diagnostic with an eligible automatic fix, preview the file and rule
   with `xlflow fix src/modules/Main.bas --rule VB044 --json`. Add `--apply`
   only after reviewing the changes. Apply edits to source and rerun the
   relevant diagnostics.
4. Run `xlflow check --json` when you also need the Excel environment checked.
   It combines lint, analyze, and doctor, so use lint and analyze separately
   for an Excel-free workflow.

Formatting, lint, analyze, rules, and fix work without Excel. They do not
update the development workbook or compile its VBA in VBE. For behavioral
verification, use `xlflow docs show run-and-test`.

For syntax, run `xlflow fmt --help`, `xlflow lint --help`,
`xlflow analyze --help`, `xlflow rules --help`, `xlflow fix --help`, or
`xlflow check --help`. For execution metadata, run
`xlflow capabilities --json`.

To inspect positive types from an explicitly owned saved UserForm pair, use
`xlflow inspect form-positive --manifest pair.json --query hover --position 3:20`
or `--query completion`. It returns JSON and requires a version-1 manifest
with exact code/Designer hashes; see the inspect command documentation. Input
positions are 1-based UTF-16, while returned ranges are 0-based UTF-16. It reads
only the selected pair using embedded partial metadata, does not alter lint or
analyze, and does not connect LSP or unsaved buffers. Unknown is not absence.
