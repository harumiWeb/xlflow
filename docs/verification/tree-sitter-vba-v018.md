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

- Windows: Go 1.26.12, amd64, CGO with UCRT64 GCC through `scripts/dev/go.ps1`.
- WSL Linux: Go 1.26.12, amd64, GCC 13.3.0; parser, ProcedureIR, calls and symbols executed successfully with Windows delegation disabled.
- Linux CLI build and the portable file-workflow script both passed. The script executed CP1252/CP932 workbook creation, pack, form round-trip, init/pull/push, inspect, lint/analyze, formatter, LSP startup/check and lock-file rejection without Windows probes. A Windows invocation of this Linux/macOS-specific harness stopped at the unsupported `new --code-page` flag and is not a Windows portable-workflow pass.
- The broad Windows run passed VBA packages, lint, LSP, formatter and static-analysis support packages. The analyzer package reached its unchanged eight-minute command deadline under concurrent load; that full run is not a pass. The focused filesystem/in-memory analyzer parity test passed, including standard/class/document modules.
- Existing tests cover exported forms, error recovery, conditional compilation, default/member calls and UTF16 LSP ranges. The focused VBA283 UTF16 test also passed separately.
- Full benchmark logs, toolchain captures, input bytes and profiles are retained in private local verification areas, outside the repository. The repository publishes the authored CST/IR observations and input hash in the linked JSON, plus the sanitized commands and timing summaries below; that JSON is not a raw benchmark log. Retention was independently checked. Private paths, host-identifying captures and profiles are not published.
- No Excel/COM or VBE oracle run was performed. No new VBE semantic conclusion is asserted.

## Bounded timing evidence and reproduction

Both comparisons use `BenchmarkParserConsumerPrecedenceIR` in `internal/vba/ast/precedence_compatibility_test.go`: 50 procedures, 6,240 UTF-8/LF bytes, SHA-256 `ff2b325985bdab06b46c3b6d7847f45f2f13e18f80456305c90bbdb4046fcca4`. Values below are BuildSource **ns/op**, in recorded order; medians use those values before rounding.

| Comparison                                               | Platform / grammar  | Per-run ns/op                          | Median ms/op |
| -------------------------------------------------------- | ------------------- | -------------------------------------- | ------------ |
| Initial overlapping load, 1 iteration × 3 runs           | Windows / v0.15.0   | 29679700, 31662000, 28987800           | 29.680       |
| Initial overlapping load, 1 iteration × 3 runs           | Windows / v0.18.0   | 88831500, 58632300, 66146800           | 66.147       |
| Independent bounded comparison, 3 iterations × 4 samples | Windows / v0.15.0   | 20323633, 14073633, 13230300, 13204100 | 13.652       |
| Independent bounded comparison, 3 iterations × 4 samples | Windows / v0.18.0   | 14023467, 13607667, 13998967, 13918967 | 13.959       |
| Independent bounded comparison, 3 iterations × 4 samples | WSL Linux / v0.15.0 | 10459283, 11525239, 11531387, 11346488 | 11.436       |
| Independent bounded comparison, 3 iterations × 4 samples | WSL Linux / v0.18.0 | 11175186, 11434734, 11701265, 11248875 | 11.342       |

The initial Windows probe used Go 1.26.12 amd64/UCRT64 CGO with GOMAXPROCS=20 and overlapped broad tests. The independent Astra comparison used Go 1.26.12 amd64 CGO, Windows UCRT64 / WSL GCC 13.3.0, GOMAXPROCS=2, GOGC=100 and GOMEMLIMIT=off. It excluded a one-iteration warmup, used separate processes in ABBA then BAAB order (A=v0.15.0, B=v0.18.0), retained build/OS caches and disabled test-result caching. Starts required host CPU below 35%; the host was shared and transient CPU spikes remained. Attempts that failed the start condition were excluded.

To reproduce the public BuildSource probe from this checkout, create a baseline module file without changing the checkout's dependency:

```powershell
rtk python -c "import pathlib,subprocess; p=pathlib.Path('.tmp-parser-018'); p.mkdir(exist_ok=True); [(p/name.replace('go.', 'baseline.')).write_bytes(subprocess.check_output(['git','show','c766ef18733b7aff56e667231d695d886489aa18:'+name])) for name in ('go.mod','go.sum')]"
```

Run one baseline sample on Windows with the repository's compiler wrapper:

```powershell
rtk powershell -NoProfile -Command '$env:GOMAXPROCS="2"; $env:GOGC="100"; $env:GOMEMLIMIT="off"; & .\scripts\dev\go.ps1 -GoArgs @("test", "-modfile=.tmp-parser-018/baseline.mod", "./internal/vba/ast", "-run=^$", "-bench=^BenchmarkParserConsumerPrecedenceIR$", "-benchtime=3x", "-count=1", "-timeout=60s")'
```

Or run the same public probe natively inside Linux/WSL with delegation disabled:

```sh
rtk proxy env XLFLOW_WSL=0 GOTOOLCHAIN=go1.26.12 GOMAXPROCS=2 GOGC=100 GOMEMLIMIT=off go test -modfile=.tmp-parser-018/baseline.mod ./internal/vba/ast '-run=^$' '-bench=^BenchmarkParserConsumerPrecedenceIR$' -benchtime=3x -count=1 -timeout=60s
```

For B, replace `-modfile=.tmp-parser-018/baseline.mod` with `-modfile=go.mod`. Warm each version once with `-benchtime=1x` and exclude that sample; then invoke the command separately in ABBA BAAB order. The initial overlapping-load command instead used `-benchtime=1x -count=3` with GOMAXPROCS=20. These commands reproduce the public workload, not the original machine's load history or the investigator's private stage-splitting/profile harness.

The initial approximately 2.2× observation was not reproduced in the independent bounded comparison: Windows +2.25%, WSL -0.82%. These measurements do not prove absence of an overall regression. The original eight-minute analyzer overrun remains a failed local full run with an unconfirmed cause. At its alarm the eight Dictionary cases were waiting in `waitParallel`; a single stack snapshot is not an execution-time distribution. Overall analyzer and Full LSP performance remain unconfirmed; the pre-existing 1199-procedure Full LSP five-minute timeout was not rerun or weakened.
