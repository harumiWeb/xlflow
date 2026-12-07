# Edit VBA in a saved workbook on Linux

Use the Linux x64 release with a closed, supported `.xlsm`. Keep the original
and make a separate copy for editing. File operations run without Excel.
Use Windows desktop Excel with VBA project access for VBE compilation and
macro execution.

## Install the Linux x64 CLI

Use the install script to fetch the latest Linux x64 release and verify its
published checksum:

```sh
curl -fsSLo install-xlflow.sh https://harumiweb.github.io/xlflow/install.sh
sh install-xlflow.sh
export PATH="$HOME/.local/bin:$PATH"
xlflow version
```

The script installs into `$HOME/.local/bin` by default. For a manual
installation, download `xlflow_linux_x86_64.tar.gz` and
`checksums-linux.txt` from the same version on
[GitHub Releases](https://github.com/harumiWeb/xlflow/releases). Verify with
`sha256sum --ignore-missing -c checksums-linux.txt`, extract the archive,
and put `xlflow` on your PATH.

## Set up a work copy and inspect the VBA

Start in a fresh directory containing the saved workbook. Substitute its name
for `Existing.xlsm`.

```sh
cp Existing.xlsm Work.xlsm
printf '%s\n' '[excel]' 'path = "Work.xlsm"' '[userform]' 'code_source = "sidecar"' > xlflow.toml
mkdir -p src/modules src/classes src/forms src/workbook
xlflow status --json
xlflow pull --backend file --json
```

The `[excel].path` setting identifies the saved workbook on disk. Use this
config file for Linux setup. The `new` and `init` commands bootstrap through
Windows Excel. Read and edit the exported files under `src/`, then run
`xlflow lint --json`. A new standard module at `src/modules/ModuleName.bas`
needs the header `Attribute VB_Name = "ModuleName"`.

## Choose where to save the change

- **Update the work copy** with `xlflow push --json`. On native Linux the
  default backend is `file`. Check `push.backend`, `target.path`, and `backup.path`
  in the result. On WSL or with an older xlflow release, use
  `xlflow push --backend file --json` for this saved-file workflow.
- **Publish a separate workbook** with
  `xlflow pack --out Deliverable.xlsm --json`. The configured workbook serves as
  the template and stays unchanged.

Read the published VBA back with a file pull in a separate directory if
you need to verify the workbook contents independently of the edited source.
Both paths perform structural checks. Use Windows Excel for a compile or
runtime check. For limits and JSON details, see [pull](../commands/pull),
[push](../commands/push), and [pack](../commands/pack). The installed CLI also
includes `xlflow docs show linux-saved-workbook` and `xlflow docs show sync-workbook`.
