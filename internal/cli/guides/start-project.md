# Start a project and check its state

Use a new directory for each project.

## Native Linux

If the workbook is open in Excel, save and close it first. Place your saved
`.xlsm` in the new project directory and run
`xlflow init Existing.xlsm --json`, using the workbook's actual filename.
It creates a work copy under `build/` and exports VBA into `src/`. Run
`xlflow docs show linux-saved-workbook` for the edit and publish steps.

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
