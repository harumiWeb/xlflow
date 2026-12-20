# tree-sitter-vba v0.18.0 integration

Issue: [#1050](https://github.com/harumiWeb/xlflow/issues/1050).

## Source identity and integration boundary

| Component                                        | Identity                                                           |
| ------------------------------------------------ | ------------------------------------------------------------------ |
| xlflow base                                      | `c766ef18733b7aff56e667231d695d886489aa18`                         |
| Previous grammar v0.15.0                         | `118b3be1f18d8475fecf79ee13000890c48a280d`                         |
| Published grammar v0.18.0                        | `abe8b2c0f9a976bc453a34b5f23e0f72ce06606b`                         |
| v0.18.0 Go module sum                            | `h1:s/kuYtaeNl048jVyV/Bb8cVQQkFhjJAZlssG1MOkE60=`                  |
| Generated parser ABI                             | `15`                                                               |
| Both versions' `vba/src/node-types.json` SHA-256 | `b92ab1d673fa42b683b61da7939abe9af20097dcc7fd19a139aeccaf3d065b8e` |

The GitHub tag API, public Git `ls-remote`, release and Go module Origin were checked independently. The release was published, not draft or prerelease. The Go module pins the generated C parser through its existing Go binding. xlflow has no separate vendored/generated grammar or bundled upstream query copy to update. The Go binding API and public node schema remain unchanged; production adapters do not need modifications.

## Observed CST and IR changes

The [recorded observations](tree-sitter-vba-v018-observations.json) retain exact source inputs and both versions' CST and ProcedureIR expression records. These are source parsing observations, not VBE evaluation, coercion or compiler-acceptance evidence.

| Input                                       | v0.15.0 ownership                                      | v0.18.0 ownership                                       |
| ------------------------------------------- | ------------------------------------------------------ | ------------------------------------------------------- |
| `result = a = 1 Or b = 2 And c = 3`         | Top value expression joins `a = 1 Or b = 2` to `c = 3` | Top value expression joins `a = 1` to `b = 2 And c = 3` |
| `If True Or False And 1 = 2 Then Work`      | Comparison owns the logical prefix                     | Outer condition joins `True` to `False And 1 = 2`       |
| `If Not a = b Or c = d And e = f Then Work` | Outer condition joins `Not a = b Or c = d` to `e = f`  | Outer condition joins `Not a = b` to `c = d And e = f`  |

The existing ProcedureIR child/parent links and byte ranges follow the repaired nesting. Regression tests assert both the CST operands and IR ownership with LF/CRLF, continued Option Explicit and a non-BMP comment. Additional controls retain RHS `Not`, loop-contained calls, subsequent statements and a later procedure. Both v0.15.0 and v0.18.0 preserve the loop call controls; they guard against the intermediate regression fixed upstream in v0.18.0.

The unchanged real-world corpus snapshot check passed on Windows. No diagnostic snapshot, corpus input, diagnostic rule or diagnostic scope was changed.

## Verification boundaries

- Windows: Go 1.26.12, amd64, CGO with `C:\msys64\ucrt64\bin\gcc.exe` through `scripts/dev/go.ps1`.
- WSL Linux: Go 1.26.12, amd64, GCC 13.3.0; parser, ProcedureIR, calls and symbols executed successfully with Windows delegation disabled.
- Linux CLI build and the portable file-workflow script both passed. The script executed CP1252/CP932 workbook creation, pack, form round-trip, init/pull/push, inspect, lint/analyze, formatter, LSP startup/check and lock-file rejection without Windows probes. A Windows invocation of this Linux/macOS-specific harness stopped at the unsupported `new --code-page` flag and is not a Windows portable-workflow pass.
- The broad Windows run passed VBA packages, lint, LSP, formatter and static-analysis support packages. The analyzer package reached its unchanged eight-minute command deadline under concurrent load; that full run is not a pass. The focused filesystem/in-memory analyzer parity test passed, including standard/class/document modules.
- Existing tests cover exported forms, error recovery, conditional compilation, default/member calls and UTF16 LSP ranges. The focused VBA283 UTF16 test also passed separately.
- A bounded 50-procedure parser/IR probe retained fixed input bytes, toolchain identities and raw timings. Initial runs overlapped broad tests and cannot establish a performance conclusion. The pre-existing 1199-procedure Full LSP five-minute timeout remains unresolved and was not rerun or weakened.
- No Excel/COM or VBE oracle run was performed. No new VBE semantic conclusion is asserted.
