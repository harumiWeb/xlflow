# Inspect workbook contents and choose a UserForm update path

## Read workbook data without executing macros

In the configured project, run `xlflow inspect workbook --json` or
`xlflow inspect sheets --json` for metadata. For saved cell data, use
`xlflow inspect range --sheet Sheet1 --address A1:B5 --json` with the actual
sheet and address. These default paths read supported saved OOXML files
without opening Excel, recalculating formulas, saving, or running VBA. Verify
the target path, sheet, and range in the result. Use `--session` for unsaved
live values in a matching Windows Excel session.

## Inspect a UserForm before deciding what to change

- Run `xlflow list forms --json` to find UserForms, then
  `xlflow inspect form FormName --designer --json` to read the Designer and control
  hierarchy. These operations use Windows Excel/VBIDE. Use `--session`
  explicitly when the required state is live. Inspection does not apply or
  rebuild a form.
- Use `xlflow form snapshot FormName --out review/FormName.yaml --json` for a
  reviewable Designer spec on disk. Add `--session` for the live Designer.
  This writes a source-side file. Inspect the snapshot and select the source
  authority before editing.
- For code only, edit the authoritative code-behind (sidecar
  `src/forms/code/<Name>.bas` or code in `.frm`, according to
  `[userform].code_source`). Use the push workflow and confirm that the chosen
  backend and options preserve the Designer as required.
- For Designer changes from a spec, use `xlflow form build` to create a
  component, or add `--overwrite` for a deliberate replacement through VBIDE
  import. The hidden `xlflow form apply` command also replaces the existing
  component through VBIDE import. If the existing component instance must be
  preserved, edit the property in the VBE Designer and export the authoritative
  state afterward.
  Use `xlflow form new` to scaffold a sidecar form in source without Excel.
  Excel-backed build normally saves its changes. Use `--session --no-save` to
  leave the result live for review, and verify on a disposable copy if the
  original live component must stay intact.

After changing a form, re-inspect controls and properties, check code-behind
preservation, and exercise the form in Excel if its behavior matters.

For syntax, run `xlflow list --help`, `xlflow list forms --help`,
`xlflow inspect --help`, `xlflow inspect form --help`, or
`xlflow form --help`. For execution metadata, run
`xlflow capabilities --json`.
