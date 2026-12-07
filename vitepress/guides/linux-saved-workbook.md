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
xlflow init Existing.xlsm --json
xlflow status --json
```

`init` copies the workbook to `build/Existing.xlsm`, writes `xlflow.toml`, and
extracts its VBA into `src/`. The original stays unchanged. Confirm the copy
path in the `init` result or `status`, then edit the files under `src/` and run
`xlflow lint --json`. A new standard module at `src/modules/ModuleName.bas`
needs the header `Attribute VB_Name = "ModuleName"`.

## Choose where to save the change

- **Update the work copy** with `xlflow push --json`. On native Linux the
  default backend is `file`. Check `push.backend`, `target.path`, and `backup.path`
  in the result.
- **Publish a separate workbook** with
  `xlflow pack --out Deliverable.xlsm --json`. The configured workbook serves as
  the template and stays unchanged.

Run `xlflow init /path/to/result.xlsm --json` from a fresh directory to verify
the published VBA independently of the edited source.
Both paths perform structural checks. Use Windows Excel for a compile or
runtime check. For limits and JSON details, see [init](../commands/init), [pull](../commands/pull),
[push](../commands/push), and [pack](../commands/pack). The installed CLI also
includes `xlflow docs show linux-saved-workbook` and `xlflow docs show sync-workbook`.
