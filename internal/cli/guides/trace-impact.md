# Understand the impact of a VBA change

Use the configured source tree that represents the behavior you plan to change.
If VBA was edited in Excel, decide whether to pull those edits before analyzing.
These commands read source without opening Excel, running macros, or changing
source or workbook files.

1. Run `xlflow architecture --json` for a project overview of modules,
   procedures, dependencies, and risk summaries. Use `--module Main` to focus
   the view while retaining whole-project resolution.
2. Run `xlflow graph dependencies --json` to inspect dependency relationships
   and cycles across components.
3. Run `xlflow impact Main.Run --json` to trace the likely impact of changing
   a specific procedure. Review the callers, callees, and test candidates
   before choosing the changes and tests.

Compare the relevant results before and after a refactor. Dynamic or unresolved
dispatch can limit what the source model proves. Run focused tests in Excel
when the change affects behavior.

For syntax, run `xlflow architecture --help`, `xlflow graph --help`,
`xlflow graph dependencies --help`, or `xlflow impact --help`. For execution
metadata, run `xlflow capabilities --json`.
