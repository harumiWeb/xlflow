# Commands and settings

Common commands include `xlflow: Check Environment`, `Restart Language Server`, `Pull`, `Push`, `Run Procedure`, `Run Test`, `Run All Tests`, `Session Start`, `Session Stop`, `Save Workbook`, and `Open Output`.

Important settings:

| Setting                               | Purpose                                                                              |
| ------------------------------------- | ------------------------------------------------------------------------------------ |
| `xlflow.path`                         | Absolute CLI path when PATH discovery fails.                                         |
| `xlflow.lsp.enabled`                  | Enable the VBA language server.                                                      |
| `xlflow.lsp.portableOnly`             | Use embedded LSP metadata only and suppress automatic update checks (default false). |
| `xlflow.lsp.logFile` / `trace.server` | Capture startup and protocol diagnostics.                                            |
| `xlflow.lsp.performanceLogging`       | Measure parsing and analysis performance.                                            |
| `xlflow.codeLens.enabled`             | Show procedure/test CodeLens actions.                                                |
| `xlflow.run.saveBeforeRun`            | Save modified documents before CodeLens execution.                                   |
| `xlflow.testing.autoDiscover`         | Discover tests for the Testing view.                                                 |

`xlflow.lsp.portableOnly` passes the same explicit policy to server launch and
`Check Environment`, restarting the server when changed. Generated caches are
not read, even when current. Older CLIs fail safely instead of retrying without
the flag. Partial metadata remains incomplete; this setting does not enable
native Excel execution or prove VBE compilation. Manual update checks remain
available. Already-running update processes are not cancelled; new automatic
checks and automatic result prompts are suppressed while selected. See
[LSP startup policy](../commands/lsp) for WSL conflicts and default behavior.

Changing the setting invalidates pending launches immediately. Obsolete
childless discovery releases the lifecycle queue without aborting its underlying
I/O; start/trace or child retirement can still delay a serialized restart.
Check Environment abandons a pending check whose path/policy selection changed
and asks you to run it again. If stopping the previous
client repeatedly fails, no replacement launches; reload the VS Code window
before retrying. A change of CLI executable/version clears old update status
even while automatic checks are disabled.

With the pinned client transport, a confirmed no-PID launch failure can recover
after the CLI path is corrected. A real child remains owned until exit/close is
observed, even if a later stop call reports logical Stopped. Ambiguous failures
remain safely blocked; missing exit observations can delay shutdown. Manual
retry/reload may be necessary and does not prove OS-process cleanup on host exit.
Availability and update checks follow the current configured selection instead
of reusing an old CLI's pending probe or executing its stale snapshot.
