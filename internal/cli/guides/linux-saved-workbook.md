# Edit VBA in a saved workbook on Linux (including WSL) and macOS

Start in a fresh working directory with a closed, supported `.xlsm`. Substitute
its name for `Existing.xlsm`.

```sh
xlflow init Existing.xlsm --json
xlflow status --json
```

`init` leaves `Existing.xlsm` unchanged. It creates `xlflow.toml`, copies the
workbook to `build/Existing.xlsm`, and extracts VBA into `src/`. Check the copy
path in the result. Read and edit the exported VBA under `src/`. If you create
`src/modules/ModuleName.bas`, give it the header
`Attribute VB_Name = "ModuleName"`. Run `xlflow lint --json` after editing.

Choose the write target:

- To update `build/Existing.xlsm` in place, run `xlflow push --json`. On Linux (including WSL) and macOS
  this defaults to the file backend. Verify `push.backend = "file"`,
  `target.path`, and `backup.path`. The file backend rejects live-session
  options.
- To create a separate workbook, run `xlflow pack --out Deliverable.xlsm --json`.
  The configured workbook is the template and stays unchanged.

To read back the published VBA, run `xlflow init /path/to/result.xlsm --json`
from a fresh directory and inspect the new `src/` tree. The file operations check workbook
structure. Use Windows Excel and VBA project access for VBE compilation
and macro execution.

For syntax, use `xlflow init --help`, `xlflow pull --help`, `xlflow push --help`, or
`xlflow pack --help`. For execution metadata, run `xlflow capabilities --json`.
