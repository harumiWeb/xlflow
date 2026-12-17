# Installation

For native macOS 15+ arm64/Intel installation, signing limits and updates, see the [Mac guide](./guides/macos). Select a formally published GitHub Release containing Darwin assets for your architecture. If no such release is available, wait until one is published.

> [!WARNING]
> The v0.40.0 GitHub Release and staged assets are not formally published, but its public Git tag remains available to Go version resolution and lacks the Windows delete-pending reader fix. Before v0.40.1 is tagged, `go install ...@latest` may select v0.40.0. Actual resolution depends on your module proxy and its available versions; the draft status does not exclude a Git tag from Go installs.

For the native Linux x64 workflow in v0.38.0 and later, follow the [saved-workbook quickstart](./guides/linux-saved-workbook) to install the CLI and edit VBA in an existing `.xlsm`.

## Homebrew on macOS and Linux

The [official tap](https://github.com/harumiWeb/homebrew-xlflow) is bootstrapped
without a formula. **Homebrew installation is not available yet.** After the
first accepted stable v0.40.1-or-newer GitHub Release is public and its generated
tap formula PR passes CI and is merged, use:

Review the tap's `Formula/xlflow.rb` before granting formula-scoped trust. This allows Homebrew to load that executable Ruby formula; it does not trust every formula or command in the tap. See [Homebrew Tap Trust](https://docs.brew.sh/Tap-Trust).

```sh
brew tap harumiweb/xlflow
brew trust --formula harumiweb/xlflow/xlflow
brew install harumiweb/xlflow/xlflow
xlflow version
```

Supported targets are macOS 15+ arm64/Intel and Linux x86_64 with **system glibc
2.39 or newer**, on Homebrew-supported systems. Linux CGO archives are tested on
Ubuntu 24.04; they are not portable static/musl executables. Linux arm64, Alpine,
old-glibc and Windows Homebrew are unsupported. Native Apple Silicon Homebrew
selects arm64; a Rosetta Homebrew installation selects Intel.

The formula installs the prebuilt CLI, README and MIT license from official
Release archive URLs with pinned SHA256. It does not build Go or install a Windows
bridge. Mac binaries have ad-hoc signatures without Developer ID or notarization;
see [signing and Gatekeeper](./guides/macos).

Update with `brew update && brew upgrade harumiweb/xlflow/xlflow`. Remove it with
`brew uninstall xlflow`, then optionally `brew untap harumiweb/xlflow`.
`xlflow update check --json` checks availability only; use Homebrew to update a
Homebrew-managed installation. The tap may lag GitHub Release during PR review.
Until the first formula exists, use the Linux installer below; for Mac select an
actual published tag with Darwin assets. v0.39 has no Mac fallback.

## Standalone Linux installer

```sh
curl -fsSLo install-xlflow.sh https://harumiweb.github.io/xlflow/install.sh
# Review the script before running it.
sh install-xlflow.sh
export PATH="$HOME/.local/bin:$PATH"
xlflow version
```

The installer verifies the archive checksum from the same public release and
installs in `~/.local/bin` by default. Override with `XLFLOW_INSTALL_DIR` or
`--install-dir`; `--no-modify-path` leaves shell startup files alone. Rerun it to
update, or use `sh install-xlflow.sh --uninstall` to remove it. Pin an actual
release with `sh install-xlflow.sh --version v0.39.1`.

If a download fails, use the tag and direct URLs in the error to retry with
`--version`, or download `xlflow_linux_x86_64.tar.gz` and `checksums-linux.txt`
from that same [GitHub Release](https://github.com/harumiWeb/xlflow/releases).
Check the exact filename/digest with `sha256sum --ignore-missing -c checksums-linux.txt`
before extracting and putting `xlflow` on PATH. Standard public URLs need no API.
The installer uses the API only for legacy filenames when a standard asset is
missing. If that lookup is rate limited, configure `GH_TOKEN` or `GITHUB_TOKEN`
and add `--github-auth` to the pinned retry. Never mix tags. If available,
`gh attestation verify xlflow_linux_x86_64.tar.gz --repo harumiWeb/xlflow` checks
provenance separately from the checksum.

Linux/macOS default to closed-file workflows. See [create or edit a saved
workbook](./guides/linux-saved-workbook); VBE compilation and macro execution
require native Windows desktop Excel.

## Recommended for Windows users

Install both the CLI and the Windows `.NET` Excel bridge for Excel
automation, VBE compilation, and macro execution. Verify the setup:

```powershell
xlflow version
xlflow doctor --json
```

`version` confirms the shell can find xlflow. `doctor` confirms Excel, the bridge, and VBA-project access. Its successful JSON result has `"status": "ok"`.

### Quick install

If you want the fastest path:

```powershell
irm https://harumiweb.github.io/xlflow/install.ps1 | iex
xlflow version
xlflow doctor --json
```

### Uninstall

Use the same script in file mode to remove the PATH entry and the `%LOCALAPPDATA%\xlflow` installation directory:

```powershell
irm https://harumiweb.github.io/xlflow/install.ps1 -OutFile .\install.ps1
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Action uninstall
```

### winget

If you just want to use xlflow on Windows with a package manager, install it with winget:

```powershell
winget install HarumiWeb.Xlflow
```

Close and reopen PowerShell after a package-manager installation if `xlflow` is not yet found. Then run the two verification commands above before creating a project.

Use `upgrade` to update an existing installation:

```powershell
winget upgrade HarumiWeb.Xlflow
```

winget availability may lag behind a GitHub Release while the manifest is submitted and accepted upstream.

Scoop is also supported:

```powershell
scoop bucket add harumiweb https://github.com/harumiWeb/scoop-bucket
scoop install xlflow
```

If you prefer a manual install, download the Windows release archive from [GitHub Releases](https://github.com/harumiWeb/xlflow/releases).

The Windows ZIP contains both `xlflow.exe` and `xlflow-excel-bridge.exe`.

Verify Windows archive integrity against `checksums.txt`:

```powershell
Get-FileHash .\xlflow_windows_x86_64.zip -Algorithm SHA256
certutil -hashfile .\xlflow_windows_x86_64.zip SHA256
```

Verify GitHub artifact attestation when available:

```powershell
gh attestation verify .\xlflow_windows_x86_64.zip --repo harumiWeb/xlflow
```

These checks validate artifact integrity and provenance metadata. They are not Windows Authenticode signing.

The `.NET` bridge executable avoids PowerShell execution policy, but it can still be blocked by AppLocker, WDAC, Defender or EDR policy, antivirus reputation, or other unsigned-executable controls in managed Windows environments.

## WSL development frontend

For local WSL file workflows, install only the Linux CLI; `/home` paths work without interop. For opt-in Excel delegation, install xlflow on both Windows and WSL. Windows owns Excel. Use the Windows installer, winget, Scoop, or Windows release archive for `xlflow.exe` plus `xlflow-excel-bridge.exe`.

From a WSL shell, install the Linux frontend with:

```bash
curl -fsSL https://harumiweb.github.io/xlflow/install.sh | sh
```

To remove the WSL frontend installed by this script:

```bash
curl -fsSL https://harumiweb.github.io/xlflow/install.sh | sh -s -- --uninstall
```

The installer writes `xlflow` to `$HOME/.local/bin` by default. Override that with `XLFLOW_INSTALL_DIR` or `--install-dir`.

From a WSL shell in a source checkout, install the current frontend build with:

```bash
task wsl-install
```

For opt-in Windows delegation, store projects under a Windows-mounted path:

```bash
cd /mnt/c/dev/my-vba-project
xlflow doctor --wsl --json
```

Linux and WSL default to local file workflows. Add `--wsl` or set `export XLFLOW_WSL=1` to delegate workbook commands to Windows xlflow; use `--wsl=false` to override it. Source-only commands such as `lint`, `fmt`, and `analyze` stay in WSL.

If WSL cannot discover `xlflow.exe` through Windows PATH interoperability, configure it explicitly:

```bash
export XLFLOW_WINDOWS_EXE='C:\Users\me\AppData\Local\xlflow\xlflow.exe'
```

WSL-only paths such as `/home/user/project` are unsupported for Excel delegation. Move the project under `/mnt/c`, `/mnt/d`, or another Windows-mounted drive.

xlflow forwards its own runtime environment variables through `WSLENV`. If workbook VBA depends on additional custom WSL environment variables, add those variable names to `WSLENV` so the Windows Excel process can read them.

## Go developers

```bash
go install github.com/harumiWeb/xlflow/cmd/xlflow@latest
```

`go install` installs `xlflow` only. It does not install the packaged `.NET` bridge sidecar `xlflow-excel-bridge.exe`.

If you need `--bridge dotnet`, use the Windows release archive or build/install the bridge separately from a source checkout, for example with `task install`.

Verify the install:

```bash
xlflow version
xlflow --help
```

Then verify the Excel environment and project boundary on Windows:

```powershell
xlflow doctor --json
```

If the command is not found, the bridge is missing, Trust Center blocks VBIDE, or WSL cannot translate the project path, use [Troubleshooting](./help/troubleshooting).

For source checkout development:

```bash
go run ./cmd/xlflow --help
```

## Shared Windows/WSL writer setup

Upgrade both CLIs and the Windows bridge together. Shared writes use the
volume-root `.xlflow-coordination-v1` namespace, which needs marker access
permissions. Old concurrent writers and unsupported shared mappings are not
safe. Crash/uncertain tokens require deliberate offline cleanup, without PID or
TTL reclamation. See [shared-file coordination](./guides/shared-file-coordination).
