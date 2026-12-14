# xlflow init

Initialize an xlflow project from an existing workbook or Excel add-in.

## Usage

```bash
xlflow init <workbook> [--userform-code-source frm|sidecar] [--with-module] [--with-skill] [--agent <provider>] [--no-update-check]
```

## Options and Arguments

| Option / argument               | Description                                                                              | Default   |
| ------------------------------- | ---------------------------------------------------------------------------------------- | --------- |
| `workbook`                      | Existing workbook or add-in to bind to the new project.                                  | required  |
| `--userform-code-source <mode>` | UserForm code source for imported projects: `sidecar` or explicit `frm` artifact import. | `sidecar` |
| `--with-module`                 | Add bundled helper modules and push them to the copied workbook.                         | false     |
| `--with-skill`                  | Install the bundled AI-agent skill.                                                      | false     |
| `--agent <provider>`            | Choose the agent skill provider.                                                         | -         |
| `--no-update-check`             | Skip the startup update check.                                                           | false     |

## Examples

```bash
xlflow init LegacyBook.xlsm
xlflow init LegacyAddin.xlam
xlflow init LegacyModel.xlsb
xlflow init LegacyBook.xlsm --userform-code-source frm
xlflow init LegacyBook.xlsm --with-module
xlflow init LegacyBook.xlsm --with-skill --agent codex --json
```

## Notes

On native Linux with v0.38.0 or later, run `xlflow init <workbook.xlsm>` with a saved workbook supported by [file pull](./pull). This creates `xlflow.toml`, copies the workbook into `build/`, and extracts its VBA into `src/` without Excel. Edit the copied project's sources and use `push` to update the copy or `pack --out` to create a separate artifact. See the [saved-workbook quickstart](../guides/linux-saved-workbook).

Local WSL initialization requires the release containing the opt-in WSL change (currently Unreleased); earlier WSL releases delegate `init` to Windows and require Excel.

Use Windows Excel or WSL delegation for `.xlam`, `.xlsb`, `--with-module`, or `--userform-code-source frm`. Linux (including WSL) init refuses collisions with existing project files. If file extraction fails, correct the input and rerun in the same directory.

> [!IMPORTANT]
> Imported UserForm projects default to `sidecar`: the bootstrap pull creates canonical Designer specs and sidecar code. Pass `--userform-code-source frm` explicitly when importing `.frm` artifacts as the code source, including workflows that rely on custom-control artifact fidelity.

`init` accepts `.xlsm`, `.xlam`, and `.xlsb` files. It copies the input workbook into `build/` without changing its filename, extension, or workbook format. For example, `xlflow init LegacyModel.xlsb` writes `build/LegacyModel.xlsb` and records that path in `xlflow.toml`.

Any source-preflight step reached during initialization uses the generated
project's `[preflight].allowed_diagnostics` policy. Registry diagnostics may be
waived explicitly, but unreadable source, duplicate components, and UserForm
artifact integrity failures remain blocking.

`.xlsb` projects use the normal VBA source layout and Excel COM/VBIDE workflow. Direct OOXML worksheet features such as formula snapshots, workbook cell diff, and pure-Go `pack` are not supported for `.xlsb`.

`init` defaults to `[userform].code_source = "sidecar"`, runs the bootstrap `pull`, and creates Designer specs under `src/forms/specs/*.yaml` plus sidecar code under `src/forms/code/*.bas` for imported UserForms. With explicit `--userform-code-source frm`, embedded code from imported `.frm` files remains authoritative. `.frm` and `.frx` are compatibility/import artifacts and generated outputs; canonical Designer specs do not require them as build inputs.

::: tip
Use `--with-module` when the imported workbook should immediately gain `XlflowAssert`, `XlflowRuntime`, `XlflowUI`, and `XlflowDebug` helpers for workbook-side tests, headless runs, scripted dialogs, and terminal-visible logging.
:::

::: warning
`--with-module` writes helpers under `src/modules/Xlflow/` and refuses to overwrite either those target files or legacy root-level helper files. Resolve any `XlflowAssert.bas`, `XlflowRuntime.bas`, `XlflowUI.bas`, or `XlflowDebug.bas` collision before retrying.
:::

## JSON Output Example

Successful `--json` output uses the xlflow envelope plus command-specific fields.

```json
{
  "status": "ok",
  "command": "init",
  "workbook": "build/LegacyAddin.xlam",
  "config": "xlflow.toml"
}
```

## Related

- [pull](./pull)
- [doctor](./doctor)
- [project structure](../reference/project-structure)

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow init` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

## Prerequisites

Start in the directory where you want to initialize the project. A supported saved `.xlsm` can be read directly on Linux (including WSL). Before local Linux/WSL initialization, use `xlflow doctor --wsl=false --json`. On Windows, use `xlflow doctor --json`; only before delegated WSL initialization use `xlflow doctor --wsl --json` to check Windows Excel and VBIDE access.

## What this command reads and changes

The input workbook stays unchanged. The generated configuration points to the copy under `build/`, and the source tree is populated from that copy.

## Effect on source-of-truth state

After initialization, use `xlflow status --json` to inspect the new project's workbook and source paths.

## Common workflows

Combine this command with the relevant [source/workbook/session workflow](../concepts/workbook-session-source), and use `--json` in scripts and agent loops.

## Common failures

Read the structured `error.code`, exit code, and recovery metadata instead of scraping terminal text. The [symptom-oriented troubleshooting guide](../help/troubleshooting) maps installation, execution, session, VS Code, and WSL failures to recovery steps.
