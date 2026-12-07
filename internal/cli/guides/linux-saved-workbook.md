# Edit VBA in a saved workbook on native Linux

Start in a fresh working directory with a closed, supported `.xlsm`. Substitute
its name for `Existing.xlsm`. The project uses `Work.xlsm` as its work copy.

```sh
cp Existing.xlsm Work.xlsm
printf '%s\n' '[excel]' 'path = "Work.xlsm"' '[userform]' 'code_source = "sidecar"' > xlflow.toml
mkdir -p src/modules src/classes src/forms src/workbook
xlflow status --json
xlflow pull --backend file --json
```

The TOML file is the project configuration. The `[excel].path` setting selects
the work copy. Read and edit the exported VBA under `src/`. If you create
`src/modules/ModuleName.bas`, give it the header
`Attribute VB_Name = "ModuleName"`. Run `xlflow lint --json` after editing.

Choose the write target:

- To update `Work.xlsm` in place, run `xlflow push --json`. On native Linux
  this defaults to the file backend. Verify `push.backend = "file"`,
  `target.path`, and `backup.path`. The file backend rejects live-session
  options.
- To create a separate workbook, run `xlflow pack --out Deliverable.xlsm --json`.
  The configured workbook is the template and stays unchanged.

To read back the published VBA, use a fresh directory with
`[excel].path` pointing to the workbook you want to verify and run
`xlflow pull --backend file --json`. The file operations check workbook
structure. Use Windows Excel and VBA project access for VBE compilation
and macro execution.

For syntax, use `xlflow pull --help`, `xlflow push --help`, or
`xlflow pack --help`. For execution metadata, run `xlflow capabilities --json`.
