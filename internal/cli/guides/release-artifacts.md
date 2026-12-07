# Produce a separate release workbook

Choose the authoritative project source and saved base. Use a distinct output
path. If a live session holds the edits you intend to release, first export
the relevant VBA to source and decide whether changes to the base workbook
also need to be saved.

## Pack without Excel

If the saved workbook has no project yet, run
`xlflow docs show linux-saved-workbook` for the configuration and initial VBA
export.

For a project created from a saved workbook, ensure that all configured source
roots exist. With the defaults, run
`mkdir -p src/modules src/classes src/forms src/workbook`. A workbook without
UserForms can leave the forms root empty. Run a check, then publish to a
separate `.xlsm`:

```sh
xlflow pack --template templates/Base.xlsm --check --json
xlflow pack --template templates/Base.xlsm --out dist/Release.xlsm --json
```

The template defaults to the configured workbook. Use `--blank` instead of
`--template` when the fixed ThisWorkbook and Sheet1 layout suffices.
`--check` performs source preflight, planning, VBA project generation, and
structural readback without publishing a workbook or creating an output
directory. Use the same
template or blank mode and Designer options for check and publication.
`pack` reads source and the saved template, and publishes the separate artifact
without launching Excel, saving a session, or changing the template.

Check the JSON result (`pack.backend = "pure-go"`,
`pack.vbe_validation = "not_performed"`) and confirm the published output
path and expected contents. For compile evidence, open the artifact in real
Excel and compile its VBA. For runtime evidence, also run a focused test or
smoke macro and verify an observable workbook result.

## Build with Excel and VBE compilation

Use `xlflow build --base templates/Base.xlsm --out dist/Release.xlsm --dry-run --json`
to check the paths and source inclusion plan without Excel or writes. To
publish, remove `--dry-run`. A real build needs Windows Excel and VBIDE access,
and uses `[build].exclude` to select release components. It applies source to
a staged copy, compiles VBA, saves and closes the copy, then publishes it.
The base stays unchanged. Verify `build.validation`, the output path and
publication result, and `build.manifest.published` for the optional companion
file. Runtime verification still requires executing representative behavior.

For syntax, run `xlflow pack --help` or `xlflow build --help`. For execution
metadata, run `xlflow capabilities --json`.
