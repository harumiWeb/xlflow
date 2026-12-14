# Work from WSL

Linux, including WSL and WSL-derived containers, uses local file workflows by default.
`new`, `init`, `pull`, `push`, and `pack` work with supported saved `.xlsm` files without
Windows xlflow, Excel, or interop. Projects can live under `/home` or any normal Linux path.
File operations validate structure; VBE compilation and macro execution still require Windows Excel.

To use Windows Excel from WSL, install xlflow on Windows and Linux, enable WSL interop,
and keep the shared project under `/mnt/<drive>/...`.

```bash
curl -fsSL https://harumiweb.github.io/xlflow/install.sh | sh
cd /mnt/c/dev/my-vba-project
xlflow doctor --wsl --json
xlflow push --wsl
xlflow run Main.Run --wsl
```

For an entire Excel session, opt in through the environment:

```bash
export XLFLOW_WSL=1
xlflow session start --json
xlflow push --fast --session --no-save --json
xlflow run Main.Run --session --json
xlflow save --session --json
xlflow session stop --json
xlflow push --wsl=false --json  # local file backend for this invocation
unset XLFLOW_WSL
```

`--wsl` is global and may appear before or after the command. Explicit CLI values override
the environment, including `--wsl=false`. `XLFLOW_WSL` accepts `1`, `0`, or unset;
other values fail unless a CLI override is supplied. Native Windows defaults are unchanged;
requesting `--wsl` on native Windows or ordinary Linux is an error. Source-only commands
remain local. No automatic delegation warning or interop probe is emitted for local file use.

Execution target and backend are independent: `push --wsl` uses the Windows Excel default,
`push --wsl --backend file` uses the Windows file backend, and `--backend excel` alone
never delegates. Explicit delegation failures do not fall back locally. If the executable
is not discoverable, set `XLFLOW_WINDOWS_EXE` to the Windows `.exe` path.
Only delegated paths require `/mnt/<drive>`; `/home` paths remain supported locally.

Local `doctor --json` and `capabilities --json` report local execution and unprobed Windows
interop. Use `doctor --wsl --json` for Windows Excel diagnostics, or add `--workbook`
to check Windows workbook access. Follow the recovery guidance if Excel state is uncertain.
