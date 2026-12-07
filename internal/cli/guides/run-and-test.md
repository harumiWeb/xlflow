# Run and test macros in Excel

Use Windows Excel, the bridge, and VBIDE access. Start or reuse the correct
xlflow session for iterative work. Inspect project and session state and
validate source first. When the edit is in source, use
`xlflow push --fast --session --no-save --json` before executing so the tests
or macro run against the edited VBA.

1. Run `xlflow macros --session --runnable --json` to find an entry point in
   the live workbook. It reads workbook metadata and does not execute the
   listed procedures. Use `xlflow test list --json` for source-side test discovery.
2. Run `xlflow test --filter SmokeTests.TestSmoke --session --no-save --json`
   with a real test name. Review the matched and executed tests and their
   results. Session runs share the live workbook and support only isolation
   `none`. Use non-session testing when you need isolation on temporary copies
   of a saved baseline.
3. If a test does not cover the intended behavior, use an explicit macro name,
   for example `xlflow run Main.Run --diagnostic --headless --session --json`
   for a macro suitable for unattended execution. Choose the interactive path
   for human-owned dialogs or UI. Check the result and inspect the relevant
   live cell, range, or other observable outcome.

VBA can change the live workbook and have side effects outside Excel. A
no-save option suppresses an explicit xlflow save and does not prevent VBA
from performing its own writes. Keep experiments in a disposable workbook.
Use `xlflow save --session --json` only when persistence is intended, and run
the wider affected tests when a change has shared callers.

For syntax, run `xlflow macros --help`, `xlflow run --help`,
`xlflow test --help`, or `xlflow test list --help`. For execution metadata,
run `xlflow capabilities --json`.
