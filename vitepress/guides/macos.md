# Native macOS file workflows

The native CLI supports macOS 15 or later on Apple Silicon (arm64) and Intel
(x86_64). It uses the same file backend as Linux. Choose a formally published
GitHub Release containing the Darwin assets below for your architecture. If no
such release is available, wait until one is published. Public Git tags remain available separately
to Go installs; see the [installation warning](../installation). Existing older
releases do not acquire Mac support merely by updating the installer script.

## Install and update

Homebrew is prepared in the [official tap](https://github.com/harumiWeb/homebrew-xlflow),
but the tap currently has no formula. After the first accepted stable v0.40.1-or-newer
release is public and its tap formula PR passes CI and is merged:

```sh
brew tap harumiweb/xlflow
brew trust --formula harumiweb/xlflow/xlflow
brew install harumiweb/xlflow/xlflow
brew update && brew upgrade harumiweb/xlflow/xlflow
```

Until then these commands cannot install xlflow. No v0.40 asset is assumed to
exist, and v0.39 is not a Mac fallback. See [Homebrew installation](../installation#homebrew-on-macos-and-linux)
for architecture selection, supported Linux restrictions and uninstalling.

### Standalone installer

Download and review the [POSIX installer](../installation). Run it with an
exact release tag containing Mac assets:

```sh
curl -fsSLo install-xlflow.sh https://harumiweb.github.io/xlflow/install.sh
# Review install-xlflow.sh, then replace TAG with the desired published tag.
sh install-xlflow.sh --version TAG
xlflow version --verbose --json
xlflow doctor --json
```

The installer selects `xlflow_darwin_arm64.tar.gz` or
`xlflow_darwin_x86_64.tar.gz` from `uname`, verifies the exact archive entry in
`checksums-darwin.txt` from the same tag, and installs to `~/.local/bin`.
It supports zsh and bash profiles and `--no-modify-path`. Run the same command
to update; `xlflow update check --json` only checks versions. Under Rosetta,
an x86_64 shell selects the Intel binary; use a native arm64 terminal for the
Apple Silicon build. VS Code uses the CLI you install; it does not download or
update CLI binaries. Set `xlflow.path` if its extension host PATH differs.

For manual installation, download the archive and `checksums-darwin.txt` from
one official [GitHub release](https://github.com/harumiWeb/xlflow/releases).
Use `shasum -a 256` and compare with the exact filename entry before extracting.
Do not mix tags. Optional GitHub artifact attestation verification establishes
build provenance separately from the checksum.

The binary has an **ad-hoc integrity signature**, without Apple Developer ID
signing or notarization. SHA-256 and GitHub provenance are not Apple approval.
If Gatekeeper blocks a downloaded binary, follow
[Apple's reviewed-software guidance](https://support.apple.com/en-us/102445)
only after verifying the source and digest, or build reviewed source yourself.
Do not disable Gatekeeper or recursively remove quarantine attributes. Respect
managed-device policies. Building from source requires the Go version in
`go.mod` and Xcode Command Line Tools (clang/Apple SDK) because tree-sitter uses
CGO. End users need neither Go nor .NET for the prebuilt native CLI.

## Work on closed files

```sh
mkdir example && cd example
xlflow new --code-page 932 --no-update-check --json
xlflow form new EntryForm --json
xlflow lint --json
xlflow analyze --json
xlflow push --json
xlflow pack --template build/Book.xlsm --out Deliverable.xlsm --json
```

`new`, `init`, `pull` and `push` use the file backend. To import an existing
saved `.xlsm`, use `xlflow init /path/to/Book.xlsm` in an empty directory.
Read/write and UserForm support have the same format limits as
[Linux saved-workbook workflows](./linux-saved-workbook). Lint/fmt/analyze,
LSP, module source editing, UserForm Designer/source authoring, saved-file
inspection and pack run locally. UserForm live builds, sessions, `run`, `test`,
COM inspection and VBE compilation require native Windows Excel. Mac Excel
does not enable those commands. `--backend excel`, `--wsl` and
`XLFLOW_WSL=1` fail with structured errors; `--wsl=false` clears inherited opt-in.

## Safety limits

Close Excel and all other writers before saved-file writes. Office owner
files and saved xlflow session records are checked, but there is no Mac Excel
open-state detector. Absence of a `~$` file does not prove closure.

Local Unix leases and atomic publication remain active. Mac coordination keys
fold case and equivalent Unicode names; IO paths keep their spelling. On
case-sensitive volumes some distinct paths may conservatively contend. Normal
local and `/Volumes` paths do not require a writable volume root.

The [Windows/WSL common protocol](./shared-file-coordination) does not prove
Mac/Windows, SMB/NFS, cross-user or cross-host exclusion. Use one canonical
project path, stop other hosts' writers and do not write concurrently through
hard-link/mount aliases or cloud-sync copies. File validation does not prove
macro execution: transfer the result to Windows Excel for that acceptance gate.
