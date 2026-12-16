# Edit VBA in a saved workbook on Linux

macOS 15+ arm64/Intel uses the same saved-file operations. See the
[Mac installation and safety guide](./macos) for the unreleased Darwin assets,
signing limits and local coordination boundaries.

Use xlflow v0.38.0 or later on Linux (including WSL) x64 with a closed, supported `.xlsm`. Keep the original
and make a separate copy for editing. File operations run without Excel.
Use Windows desktop Excel with VBA project access for VBE compilation and
macro execution.

## Install the Linux x64 CLI

Use the install script to fetch the latest published Linux x64 release and verify
its checksum. For Homebrew availability and the Linux glibc restriction, see
[installation](../installation#homebrew-on-macos-and-linux).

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

To build from source, use the Go version specified in `go.mod` and a C compiler,
then run the following from the repository root:

```sh
mkdir -p "$HOME/.local/bin"
CGO_ENABLED=1 go build -o "$HOME/.local/bin/xlflow" ./cmd/xlflow
export PATH="$HOME/.local/bin:$PATH"
xlflow version
```

## Create a project from scratch

In an empty directory:

```sh
xlflow new Example --json
xlflow module new Greeting --type standard --json
# Edit src/modules/Greeting.bas.
xlflow lint --json
xlflow push --backend file --json
xlflow pack --blank --out Deliverable.xlsm --json
```

`new` creates `xlflow.toml`, UTF-8 VBA source and `build/Example.xlsm` with the
scaffold VBA embedded. Omit the name for `build/Book.xlsm`. The default VBA code
page is 1252; use `xlflow new Example --code-page 932 --json` for Japanese text.
`push` updates the work copy; `pack --blank` creates a separate one-sheet workbook.
For hand-written blank-pack source, use document-module filenames
`src/workbook/ThisWorkbook.bas` and `src/workbook/Sheet1.bas`. Re-extract the result
with `xlflow init /path/to/Deliverable.xlsm --json` in a fresh directory to verify
its source, then transfer to Windows Excel for VBE compile and macro execution.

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

- **Update the work copy** with `xlflow push --json`. On Linux (including WSL) the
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
