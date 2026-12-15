# xlflow analyze

Analyze VBA source for runtime-risk patterns without Excel COM.

## Usage

```bash
xlflow analyze [--performance-log]
```

## Options and Arguments

| Option / argument   | Description                                                   | Default |
| ------------------- | ------------------------------------------------------------- | ------- |
| `--json`            | Return structured analysis findings.                          | false   |
| `--performance-log` | Write analyzer stage timings and workload counters to stderr. | false   |

## Examples

```bash
xlflow analyze
xlflow analyze --json
xlflow analyze --performance-log
xlflow analyze --json --performance-log
```

## Notes

::: tip
Use `analyze` for fast source-level feedback before opening Excel.
:::

Procedure complexity measurements are deliberately a separate source-only
surface. Use [`xlflow metrics`](./metrics) for the twelve core deterministic
procedure metrics, architectural procedure/module hotspot rankings, and
optional `[metrics.thresholds]` / `[metrics.hotspots]` policies. `analyze` does
not populate that payload, does not apply metrics thresholds or hotspot
selectors, and keeps the existing `analysis_metrics.module_state` contract
unchanged. `MX001` and `MX002` diagnostics are owned by `metrics`, not by the
analyzer rule registry or `[analyze].disabled_rules`.

`VBA203` tracks each recognized `Application` state write through normal,
early-exit, error-handler, termination, and unknown CFG exits. A direct saved
value (including an exact saved-variable copy) restores the state only when it
reaches that exit on every path; cleanup labels are supported. It covers
`ScreenUpdating`, `EnableEvents`, `DisplayAlerts`, `Calculation`, `StatusBar`,
`Cursor`, `Interactive`, `AskToUpdateLinks`, `AutomationSecurity`, and
`CutCopyMode`. The existing Push/Pop helper exception still prefers same-module
Pop/Restore helpers and accepts a uniquely resolved project-visible standard
module pair. Ambiguous, missing, external, or dynamically bound helper paths
are not treated as proof of restoration. This internal analysis does not add
fields to JSON output or report new caller-level diagnostics.

> [!IMPORTANT]
> Error-level, unknown-severity, or empty-severity findings return a failure
> status and exit code `1`. Warning- and information-level findings remain
> visible in the output but return status `ok` and exit code `0`.

### Performance logging

`--performance-log` is an opt-in developer aid for understanding batch analyzer
cost. It writes line-oriented records to stderr, so it is safe to combine with
`--json` and pipe stdout to a single JSON decoder. Records use
`operation="analyze/stage"` and include the stage name, elapsed duration, call
count, result count, and an `ok`, `error`, or `canceled` outcome. The measured
stages cover source discovery and reading, parsing, procedure IR and CFG
construction, effect and object summaries, project context and symbols,
TypeLib loading, project-wide and procedure-local diagnostics, typed Excel,
ByRef, and compile-equivalent diagnostics, suppression/finalization, and the
complete `analyze_total` operation. The canonical stage labels include
`project_context_indexes`, `procedure_local_diagnostics`,
`typed_excel_diagnostics`, and `suppression_and_finalize`.

`procedure_local_diagnostics` remains the parent stage for procedure-local
work. With profiling enabled, aggregate child stages attribute that work to
`procedure_local/source_scan`, `procedure_local/runtime`,
`procedure_local/array`, `procedure_local/object`,
`procedure_local/dictionary`, `procedure_local/error`,
`procedure_local/dataflow`, `procedure_local/resource`,
`procedure_local/excel`, `procedure_local/application_state`, and
`procedure_local/other`. These are aggregate domain records, not per-procedure
timers. Parallel procedure analysis reports cumulative worker time for a
domain, so child timings are not a wall-time partition and may exceed the
parent stage.

The performance output includes stable aggregate workload counters:
`file_count`, `procedure_count`, `statement_count`, `expression_count`,
`call_site_count`, `cfg_block_count`, `cfg_edge_count`, and
`project_symbol_count`, `line_count`, and `module_declaration_count`.
Counter records use the existing `operation="analyze/counter"` stderr shape;
stage records use `operation="analyze/stage"`.
`line_count` uses physical source lines and excludes a terminal newline from the
count.
Subsystem worklist counters such as `object_summary_evaluations`,
`object_entry_flow_evaluations`, and `byref_diagnostic_passes` may also appear.
Procedure-local work counters include candidate counts
(`runtime_candidate_procedures`, `array_candidate_procedures`,
`object_candidate_procedures`, `dictionary_candidate_procedures`,
`error_candidate_procedures`, `dataflow_candidate_procedures`,
`resource_candidate_procedures`, `excel_candidate_procedures`, and
`application_state_candidate_procedures`), traversal counts
(`source_line_scans`, `runtime_cfg_walks`, `array_cfg_walks`,
`dictionary_cfg_walks`, `error_cfg_walks`, `dataflow_cfg_walks`,
`resource_cfg_walks`, and `excel_cfg_walks`), and
`semantic_kernel_runs`. They describe work performed: candidates pass the
relevant rule gate, traversals start a source/CFG walk, and kernel runs invoke
a valid semantic-domain kernel. Findings are not counted by these counters.
Array analysis also reports `array_kernel_runs`, `array_cfg_walks`, and
`array_projection_runs`. The kernel counter records one immutable array
semantic-result materialization per applicable procedure revision, the walk
counter records started array fixed-point traversals, and the projection
counter records enabled, applicable array projectors. Enabling several array
rules therefore increases projection work without multiplying the canonical
kernel or its main CFG walk. `VBA241` consumes shared facts without another
walk; an applicable `VBA226` shape policy may use an explicitly separate
secondary pass. These counters are stderr-only performance telemetry and do
not change findings, JSON output, or LSP diagnostics.
Applicability planning also reports one decision per procedure and gated
domain: `planned_*_runs` and `skipped_*_runs` for runtime, array, object,
dictionary, error, dataflow, resource, Excel, and application-state domains
(for example, `planned_array_runs` / `skipped_array_runs` and
`planned_dataflow_runs` / `skipped_dataflow_runs`). A planned run includes
unknown or incomplete applicability; a skipped run requires a proven-absent
prerequisite. These counters measure planner decisions, while candidate,
traversal, and kernel counters retain their existing meanings. They are
stderr-only performance telemetry and do not change findings, their order,
exit status, or the JSON schema.
Project-level capability planning adds build counters for the revision-scoped
semantic builders: `capability_typedb_builds`, `capability_resolution_builds`,
`capability_effects_builds`, `capability_array_builds`,
`capability_object_builds`, `capability_dataflow_builds`,
`capability_dictionary_builds`, `capability_application_state_builds`,
`capability_event_reentry_builds`, `capability_public_api_type_index_builds`,
and `capability_excel_loop_symbols_builds`. The enabled diagnostic requirements
are closed transitively before these builders run. Required capabilities are
constructed at most once per analysis revision; an unrequired capability is
not built and remains zero. If elapsed capability stages are enabled, they use
the corresponding `capability_*` stage name. These counters and stages are
stderr-only observations, not findings or JSON fields.
Resolution-dependent builders reuse the shared resolved project inputs, and
rules do not construct hidden project context as a fallback. Array, object,
Dictionary/Collection, and Excel-loop participant filtering is conservative:
uncertain, recovered, ambiguous, dynamic, unresolved, or incomplete evidence
keeps the affected domain on the complete participant set. Compile-equivalent
diagnostics remain available regardless of optional runtime-analysis settings.
The main procedure path also exposes plan-level counters:
`analysis_plans` (procedure plans), `planned_kernel_runs` (kernels retained by
the dependency closure), `skipped_kernel_runs` (enabled kernels proven
irrelevant), and `semantic_results_reused` (additional projections reading an
already materialized immutable result). Results are scoped to one procedure
and analysis revision; these counters do not represent persistent or cross-run
caching. They are stderr-only observations, not findings or JSON fields.

Data-flow planning also exposes independent lane decisions and work:
`planned_generic_dataflow_runs` / `skipped_generic_dataflow_runs` cover
`VBA224`, `VBA236`, and `VBA239`, while
`planned_http_dataflow_runs` / `skipped_http_dataflow_runs` cover `VBA246` and
`VBA247`. `generic_dataflow_kernel_runs` and
`http_dataflow_kernel_runs` count materialized lane results;
`generic_dataflow_cfg_walks` and `http_dataflow_cfg_walks` count their CFG
walks. Each lane is decided once per procedure and materialized at most once
per procedure and analysis revision. An unplanned lane starts neither its CFG
walk nor its kernel. Existing aggregate `dataflow_cfg_walks` and
`semantic_kernel_runs` remain compatibility measurements and are not lane
sums. All these values are stderr-only and do not change findings, JSON, or
LSP diagnostics.
Large-module profiles also expose maximum dimensions:
`max_lines_per_file`, `max_procedures_per_file`, `max_calls_per_file`,
`max_statements_per_procedure`, `max_cfg_blocks_per_procedure`, and
`max_cfg_edges_per_procedure`. Counters are workload measurements, not
findings. Timings vary by machine and Go toolchain; use them for same-
environment comparisons rather than fixed pass/fail limits.
The flag does not change findings, their order, exit status, or the JSON schema.
`check` has no performance-log option.

For the reproducible ROneCOne CPU and heap workflow, keep fixture materialization
outside the timed `analyze-only` benchmark and run the explicit leaf benchmark
with `-benchtime=1x -count=1` as documented in the
[static-analysis corpus specification](https://github.com/harumiWeb/xlflow/blob/main/docs/specs/static-analysis-corpus.md).
Use `go tool pprof` on the resulting files to inspect CPU, allocation-space,
allocation-object, and heap-in-use views. These developer profiles are written
to temporary paths and are never part of analyzer JSON output.

For reproducible developer measurements, use `rtk task bench:analyze-single-module`
for the synthetic large-module workloads, `rtk task bench:analyze` for the
existing multi-module baselines, and `rtk task bench:corpus` for the checked-in
real-world corpus. The explicit ROneCOne leaf benchmark command and its
developer-only execution boundary are documented in the
[static-analysis corpus specification](https://github.com/harumiWeb/xlflow/blob/main/docs/specs/static-analysis-corpus.md).

## Rules

The generated [static-analysis diagnostic catalog](../reference/diagnostics) is
the authoritative reference for rule metadata, including configuration,
default state, scope, precision, preflight behavior, and inline suppression.

| Code     | Severity              | Description                                                                                                                                                          |
| -------- | --------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `VBA101` | warning               | Object variable assignment likely missing `Set`.                                                                                                                     |
| `VBA102` | warning               | Object-returning project function assignment likely missing `Set`.                                                                                                   |
| `VBA103` | warning               | Object-returning function body likely missing `Set <FunctionName> = ...`.                                                                                            |
| `VBA104` | error                 | Known Excel object/member mismatch such as `Worksheet.DisplayGridlines`.                                                                                             |
| `VBA105` | error                 | Removed `XlflowLog` trace helper call.                                                                                                                               |
| `VBA106` | error                 | Removed `XlflowSetTraceFile` trace helper call.                                                                                                                      |
| `VBA201` | warning               | `Range.Find` result is dereferenced before a `Nothing` check.                                                                                                        |
| `VBA202` | warning               | Object variable may be used before an obvious `Set` assignment.                                                                                                      |
| `VBA203` | warning               | `Application` state is changed without an obvious restore path.                                                                                                      |
| `VBA204` | warning               | Normal execution can fall through into an error-handler label.                                                                                                       |
| `VBA205` | warning               | Ambiguous Excel workbook or worksheet scope depends on UI state or ordering.                                                                                         |
| `VBA206` | warning               | Runtime-safety warning for temporary, property/member, indirect, or uncertain ByRef arguments.                                                                       |
| `VBA207` | warning / information | `Dictionary` or `Collection` item access has no obvious existence guard.                                                                                             |
| `VBA208` | warning               | `ReDim Preserve` is used on a multi-dimensional array.                                                                                                               |
| `VBA209` | warning               | Object or array is compared with scalar equality.                                                                                                                    |
| `VBA210` | warning               | Function or Property Get may reach normal exit without a valid return assignment.                                                                                    |
| `VBA211` | error                 | Expanded known Excel object/member mismatch.                                                                                                                         |
| `VBA212` | warning               | `Nothing`/`IsArray` guard and matching nested access share an eager Boolean/selection expression.                                                                    |
| `VBA213` | warning               | Direct Dictionary iteration key is used as an object or value.                                                                                                       |
| `VBA214` | warning               | `On Error Resume Next` extends beyond a narrow compatibility probe.                                                                                                  |
| `VBA215` | warning               | `Range.Find`/`Replace` omits saved Excel search settings.                                                                                                            |
| `VBA216` | error                 | A range expression mixes distinct explicit worksheet roots.                                                                                                          |
| `VBA217` | warning               | A last-row calculation has an implicit root or unstable boundary strategy.                                                                                           |
| `VBA218` | warning               | An Excel API failure contract is consumed without its required guard.                                                                                                |
| `VBA219` | warning               | A local Workbook or VBA file handle can exit without a matching Close.                                                                                               |
| `VBA220` | warning               | An Excel or UserForm event handler can re-enter itself or a related event.                                                                                           |
| `VBA221` | warning               | A local helper can leave an Application property changed for its caller.                                                                                             |
| `VBA222` | warning               | A public API exposes an inaccessible, ambiguous, or unresolved type.                                                                                                 |
| `VBA223` | warning               | Likely hardcoded secret detected in VBA source.                                                                                                                      |
| `VBA224` | warning               | Conservative procedure-local analysis finds untrusted data at a sensitive API.                                                                                       |
| `VBA225` | warning               | Cell-by-cell Excel object-model work is repeated inside a non-trivial loop.                                                                                          |
| `VBA226` | warning               | A `Range.Value` result is used with an unsafe scalar or array shape assumption.                                                                                      |
| `VBA227` | warning               | Array allocation, lifecycle, dimension, bound, or object-element safety is not proven.                                                                               |
| `VBA228` | error                 | Definite ByRef type or array-shape mismatch rejected by the VBE; blocks source preflight.                                                                            |
| `VBA229` | error                 | Unresolved procedure-local `As <Type>` identifier; blocks source preflight.                                                                                          |
| `VBA230` | warning               | Dictionary `CompareMode` is changed after an entry was added.                                                                                                        |
| `VBA231` | warning               | Dictionary `Keys` or `Items` is repeatedly materialized in a loop.                                                                                                   |
| `VBA232` | warning               | Dictionary key normalization is inconsistent.                                                                                                                        |
| `VBA233` | warning               | A late-bound Dictionary uses an undefined Scripting comparison constant.                                                                                             |
| `VBA234` | warning               | A Collection is mutated while the same object is being enumerated.                                                                                                   |
| `VBA235` | warning               | A zero-based index is used directly with a one-based Collection.                                                                                                     |
| `VBA236` | warning               | A process-launch command may combine external input, an unquoted executable path, a command-line secret, or unobserved execution.                                    |
| `VBA237` | warning               | Error handling or an ignored success result loses failure information across a resolved local call chain.                                                            |
| `VBA238` | warning               | A loop repeatedly resolves an invariant Excel object-model member chain that can be cached outside the loop.                                                         |
| `VBA239` | warning               | A SQL statement may combine external input, dynamic identifiers, locale-sensitive values, manual quoting, or wildcard input before execution.                        |
| `VBA240` | warning               | Opt-in project-wide analysis of module-level mutable state, lifecycle coupling, and read/write metrics.                                                              |
| `VBA241` | warning / information | `ReDim Preserve` repeatedly resizes an array inside a reachable loop.                                                                                                |
| `VBA242` | information / warning | An expensive operation targets an entire row, column, worksheet, or unbounded `UsedRange`.                                                                           |
| `VBA243` | information / warning | A bulk or repeated `Range.Value` transfer may benefit from `Range.Value2` when Date/Currency coercion is not required.                                               |
| `VBA244` | information / warning | A confirmed recursive or cyclic procedure dependency was found; one deterministic witness is reported per cyclic SCC, and dangerous effects elevate it to `warning`. |
| `VB052`  | error                 | Project-local call target is provably missing or known non-callable; blocks source preflight.                                                                        |
| `VB053`  | error                 | Bare Enum member has multiple visible project candidates with no lexical winner; blocks source preflight.                                                            |
| `VB054`  | error                 | `RaiseEvent` target is undeclared in the same object module; blocks source preflight.                                                                                |
| `VBA245` | warning               | A destructive or state-dependent file operation may receive an unsafe, relative, wildcard, overwritten, traversing, or external-input path.                          |
| `VBA246` | warning               | A recognized HTTP client may expose credentials, weaken TLS validation, log authorization data, or download and launch executable content.                           |
| `VBA247` | warning               | A ServerXMLHTTP or WinHTTP request may be sent without a proven finite timeout.                                                                                      |
| `VBA248` | warning               | A call passes opaque positional Boolean literals that obscure the requested behavior.                                                                                |
| `VBA249` | error                 | A constant, type, CFG, and dataflow fact proves an expression will fail at runtime on every relevant reachable path.                                                 |
| `VBA250` | warning               | A `Worksheet.Select` or `Range.Select` operation lacks a proven active workbook or worksheet precondition.                                                           |
| `VBA251` | warning               | A typed Excel `Match`, `VLookup`, or `HLookup` call omits its match-mode argument and relies on approximate matching.                                                |
| `VBA252` | warning               | A typed `Excel.WorksheetFunction` member is absent from the complete generated TypeLib member set.                                                                   |
| `VBA260` | warning               | A resolved `ThisWorkbook.Worksheets("name")` access can use the worksheet's stable CodeName.                                                                         |
| `VBA261` | information           | A worksheet function is dispatched through `Excel.Application` instead of the explicit `WorksheetFunction` object.                                                   |
| `VBA262` | warning               | A bare Excel host bracket expression such as `[A1]` hides its object-model binding.                                                                                  |
| `VBA253` | warning               | Known implicit, indexed, or recursive default-member access is used where the member can be made explicit.                                                           |
| `VBA254` | information / warning | Default-member access is unbound, late-bound, or incomplete and should be reviewed when the project opts in.                                                         |
| `VBA255` | information / warning | Bang notation (`receiver!name`) relies on stringly typed/default-member semantics.                                                                                   |
| `VBA256` | warning               | A procedure-local scalar assignment is never read before the value is overwritten or the procedure exits.                                                            |
| `VBA259` | warning               | A `Select Case` item or `Case Else` branch can never execute because earlier `Case` items already cover every matching selector value.                               |
| `VBA265` | warning               | A private-procedure parameter is never referenced in the procedure body.                                                                                             |
| `VBA266` | warning               | A module-level `Private Const` declaration is never referenced in the module.                                                                                        |
| `VBA267` | information           | A `Private Type` member is never accessed through a resolvable member expression.                                                                                    |
| `VBA268` | warning               | A procedure-local scalar variable is read but never assigned.                                                                                                        |
| `VBA269` | warning               | A procedure-local variable is read on a path where no assignment is guaranteed to have executed.                                                                     |
| `VBA270` | warning               | A worksheet-visible `Function` in a standard module is named after a valid A1 or R1C1 cell reference, so worksheet formulas resolve the cell instead.                |
| `VBA271` | warning               | A `ParamArray` parameter is always passed as a zero-based `Variant` array despite `Option Base 1`.                                                                   |
| `VBA272` | warning               | A qualified `VBA.Array(...)` call returns a zero-based array despite `Option Base 1`; unqualified `Array(...)` honors `Option Base`.                                 |
| `VBA278` | warning               | A public class/form/document member name contains an underscore that collides with `<Interface>_<Member>` or `<Object>_<Event>` naming.                              |
| `VBA279` | warning               | A non-Private `Enum` is declared inside a worksheet or workbook document module.                                                                                     |
| `VBA280` | warning               | A public-facing `Property Let`/`Set` has no matching `Property Get`, forming a write-only API.                                                                       |
| `VBA281` | warning               | A public member matches a verified implemented `<Interface>_<Member>` binding or an event handler is declared `Public`.                                              |
| `VBA282` | warning               | A module with a predeclared default instance references its own name, binding to the shared instance instead of `Me`.                                                |
| `VBA283` | warning               | An `IsMissing` argument is not a direct Optional Variant parameter of the containing procedure.                                                                      |

Disable configurable analyzer rules with `[analyze].disabled_rules`:

```toml
[analyze]
disabled_rules = ["VBA205", "VBA211"]
```

Legacy per-rule booleans such as `forbid_unqualified_excel_objects = false` remain accepted for compatibility, but xlflow emits a deprecation warning. If both formats disagree, `disabled_rules` takes precedence and xlflow reports a conflict warning.

Use inline suppression comments for intentional local exceptions while keeping rules enabled globally:

```vb
' xlflow:disable-next-line VBA205
Range("A1").Value = 1

Cells(1, 1).Value = 2 ' xlflow:disable-line VBA205
```

Multiple IDs may be listed with spaces. Unknown IDs, unsupported preflight-blocking IDs, and suppressions that no longer match an analyzer diagnostic are reported as warnings.

`VBA205` reports active UI roots such as `ActiveWorkbook` and `Selection`, unqualified worksheet members (`Range`, `Cells`, `Rows`, and `Columns`), unqualified `Sheets` / `Worksheets`, numeric `Workbooks(...)` / `Windows(...)` indices, discarded `Workbooks.Open` results, and `ThisWorkbook` in add-in standard modules. It names the ambiguous root and suggests an explicit workbook, worksheet, range, or captured open result. In an add-in, sheet-collection guidance uses an explicit caller workbook rather than `ThisWorkbook`. Intentional interactive entrypoints can use the local suppression shown above.

`VBA210` checks every reachable path to a `Function` or `Property Get` normal exit, including `Exit Function`, `Exit Property`, error-handler paths that return normally, and shared cleanup labels. A dominating return assignment satisfies all paths; VBA's default-initialized return value does not. Known non-returning `Err.Raise` statements are treated as exceptional exits rather than normal fallthrough. Object returns require `Set`, known value returns require ordinary assignment or `Let`, and the diagnostic reason identifies a representative uncovered exit when practical. The rule is opt-in through `detect_function_return_path` and remains batch-only.

Rules `VBA201` through `VBA206`, `VBA208`, `VBA209`, `VBA211`, `VBA212`, `VBA214` through `VBA227`, `VBA230` through `VBA239`, `VBA241`, `VBA244` through `VBA247`, and `VBA249` through `VBA252` are enabled by default. `VBA230` through `VBA239`, `VBA241`, and `VBA245` through `VBA248` and `VBA250` through `VBA252` are warning-level, non-blocking, and inline-suppressible. `VBA249` is an error-level, non-blocking, procedure-local rule available in realtime diagnostics; it reports only runtime failures proven by shared constant, type, control-flow, and dataflow facts and remains silent for unknown values, Variants, and late-bound cases. `VBA250` is a warning-level, non-blocking, procedure-local rule available in realtime diagnostics; it reports a `Worksheet.Select` or `Range.Select` call only when the required active workbook or worksheet cannot be proven on every reachable path. `VBA251` is a warning-level, non-blocking, high-precision, procedure-local rule available in realtime diagnostics; it reports typed Excel lookup calls that omit their match-mode argument and remains silent for explicit, unresolved, late-bound, and user-defined calls. `VBA252` is a warning-level, non-blocking, high-precision, procedure-local rule available in realtime diagnostics; it reports typed `Excel.WorksheetFunction` member calls absent from the complete generated TypeLib member set and remains silent when the type database is incomplete or the receiver is unresolved, late-bound, or user-defined. `VBA241` is non-blocking and inline-suppressible; it may use `information` for a single non-nested loop with loop-invariant dimensions and `warning` for loop-variable growth or nested loops. `VBA237` is interprocedural and Full-only in LSP; `VBA238`, `VBA239`, `VBA241`, and `VBA245` through `VBA252` are procedure-local and available in realtime diagnostics. `VBA244` is project-wide, batch-only, non-blocking, and inline-suppressible; it reports one deterministic representative witness per cyclic strongly connected component (SCC), retaining the closed path in JSON rather than enumerating every simple cycle. `VBA222` is a batch-only warning that checks public function/property return types, all public parameters, and custom event parameters against project visibility and the available TypeLib database. Standard modules and `VB_Exposed=True` classes/interfaces are public API surfaces; private or unexposed project types, ambiguous names, and unresolved external types are reported conservatively. Host-required event handlers are excluded. Suppress an intentional case with `xlflow:disable-line VBA222` or `xlflow:disable-next-line VBA222`, or add `VBA222` to `[analyze].disabled_rules`. `VBA248` is an opt-in warning-level, non-blocking, procedure-local rule available in realtime diagnostics; declaration-level Boolean-control metrics remain part of `xlflow metrics` rather than a declaration diagnostic.

`VBA276` is enabled by default; `VBA273`, `VBA274`, `VBA275`, and `VBA277`
remain opt-in. These parameter-passing diagnostics are available in batch,
realtime, and LSP analysis. They cover implicit `ByRef`, reassigned
effective-`ByVal` parameters, `ByRef` parameters proved safe to change to
`ByVal`, misleading Property Let/Set value-parameter `ByRef`, and redundant
explicit `ByRef`. Unknown call boundaries suppress the can-be-ByVal claim.
The explicit-`ByRef` and redundant-`ByRef` style flags are mutually exclusive.

`VBA283` is a default-on warning for `IsMissing` calls whose argument is not a
direct Optional Variant parameter of the current procedure. It accepts omitted
parameter types as Variant, allows explicit defaults, and treats parentheses
as transparent. Only calls resolved as the VBA intrinsic are checked;
unresolved calls and other receivers remain silent. Disable it with
`[analyze].disabled_rules = ["VBA283"]` or suppress an individual finding with
`xlflow:disable-line VBA283` / `xlflow:disable-next-line VBA283`.

`VBA253`, `VBA254`, and `VBA255` are opt-in typed default-member rules through
`detect_implicit_default_member_access`,
`detect_unbound_default_member_access`, and `detect_bang_notation`.

`VBA256` is opt-in and reports high-confidence dead stores for procedure-local
scalar assignments. Enable it with `detect_dead_stores = true`.

`VBA259` is opt-in and reports `Select Case` items or `Case Else` branches
that can never execute because earlier items already cover every matching
selector value. Enable it with `detect_unreachable_select_case = true`.

`VBA271` and `VBA272` are opt-in `Option Base` consistency rules; enable them
with `detect_option_base_paramarray_inconsistency` and
`detect_option_base_array_inconsistency`. They report only inside modules
declaring `Option Base 1`: `VBA271` reports `ParamArray` parameters, and
`VBA272` reports `VBA.Array(...)` calls with an explicit `VBA` receiver.
Unqualified `Array(...)` honors `Option Base` and is not reported.

`VBA265` through `VBA269` are opt-in unused-declaration rules; enable them with
`detect_unused_parameters`, `detect_unused_private_constants`,
`detect_unused_udt_members`, `detect_never_assigned_variables`, and
`detect_unassigned_variable_usage`. They exclude externally fixed signatures —
event handlers, `Implements` members, `WithEvents` callbacks, and dynamically
invoked procedures — and fail open on unresolved or ambiguous shapes.
`VBA270` is an opt-in file-local rule enabled with
`detect_udf_cell_reference_names`; it reports worksheet-visible `Function`
declarations in standard modules whose names parse as valid A1 or absolute
R1C1 cell references within the current worksheet limits, and skips `Private`,
`Friend`, non-`Function`, `Option Private Module`, and non-standard-module
declarations that cannot produce a UDF.
`VBA278` through `VBA282` are opt-in class/interface public-API rules:
`VBA278` (`detect_public_member_underscore_names`) reports public object-module
member names containing underscores that collide with `<Interface>_<Member>`
and `<Object>_<Event>` naming; `VBA279` (`detect_document_module_public_enum`)
reports non-Private `Enum` declarations inside document modules;
`VBA280` (`detect_write_only_property`) reports public-facing
`Property Let`/`Set` members without a matching `Property Get`;
`VBA281` (`detect_public_interface_event_members`) reports public members
matching a verified implemented interface binding and explicitly `Public` event
handlers; and `VBA282` (`detect_predeclared_instance_access`) reports self-name
references inside modules that own a predeclared default instance.
Complete default-member runtime failures are reported by `VBA249`, while
`VBA202` retains ownership of proven error-91 object-use-before-`Set`/`Nothing`
cases.

`VBA223` is a default-enabled, non-blocking, file-local, realtime warning. It uses structural credential patterns, ignores obvious placeholders where possible, and redacts source snippets with `[REDACTED]`.

`VBA224` is a conservative, procedure-local warning: it reports source, sink, and propagation path context, treats unsupported transformations as unknown, does not propagate taint across procedures, and does not block preflight. Literals and explicit constant/allowlist branches are accepted; `EncodeURL` is accepted only for HTTP URLs, while generic `Trim`, `CStr`, `Replace`, `IsNumeric`, and `Len` do not remove taint. Use `xlflow:disable-line VBA224`, `xlflow:disable-next-line VBA224`, or `[analyze].disabled_rules = ["VBA224"]` for an intentional flow. `VBA206` remains a configurable warning for literal temporaries, parenthesized, property/member, array-element, indirect, and otherwise uncertain ByRef forms. Literal arguments do not produce blocking `VBA228` errors because the VBE evaluates them as temporary values. `VBA228` owns only explicit statically incompatible bare value/object/array variables and `Long`/`LongPtr`/`LongLong` mismatches, including named arguments; it is always enabled, cannot be suppressed by `VBA206` settings or inline comments, and blocks source preflight. Array-valued Function return slots retain their array shape, local values shadow same-named procedures, and callee-module-qualified project types match the callee's unqualified type declaration; a different module qualification remains incompatible. `Object`, `Variant`, `Any`, unresolved, and late-bound types remain uncertain and do not produce `VBA228`. The legacy `detect_byref_argument_mismatch` key remains supported for `VBA206`. Rules `VBA207`, `VBA210`, and `VBA213` are opt-in through legacy `[analyze]` settings because they are more dataflow-sensitive. `VBA207` uses `warning` when absence is definite and `information` when existence is unknown. `VBA213` applies only when a known `Scripting.Dictionary` is iterated directly and the key variable is used as an object or value; ordinary key iteration remains valid. `VBA214` is warning-only and allows one compatibility probe followed by `On Error GoTo 0` (with optional `Err.Number` inspection and `Err.Clear`); scopes containing wider control flow, calls, or un-restored exits are reported without severity escalation or preflight blocking. `VBA215` requires explicit `Find` `LookIn`, `LookAt`, `SearchOrder`, and `MatchByte`, or `Replace` `LookAt`, `SearchOrder`, `MatchCase`, and `MatchByte`, because Excel can reuse saved Find/Replace dialog or macro settings when they are omitted. `VBA216` blocks preflight only when xlflow can prove that explicit range roots refer to different worksheets. `VBA217` guides last-row calculations that rely on the active sheet, `End(xlDown)`, unadjusted `UsedRange.Rows.Count`, or `CurrentRegion`; it does not block preflight. `VBA218` accepts `On Error GoTo <label>` for exception-raising APIs, or only a narrow `On Error Resume Next` probe that checks `Err` and immediately restores `On Error GoTo 0`; an unbounded `Resume Next` scope is not sufficient. `Variant/Error` APIs require `IsError` before consumption. `VBA219` tracks only captured local `Workbooks.Open` results and VBA `Open ... As #handle` calls. It accepts direct local aliases, error-handler cleanup labels, pre-Open file-number aliases, and ownership transfer only at an object-returning Function's normal exit; it intentionally does not assume that parameters, helper calls, or other COM resources are owned. Diagnostics `VBA101` through `VBA106` are always enabled.

Dictionary/Collection analysis recognizes early-bound and late-bound Dictionaries, local construction, direct aliases, additions/removals, `.Exists` branches, and uniquely resolved local helper effects. `VBA230` checks `CompareMode` ordering, `VBA231` catches repeated `.Keys`/`.Items` allocation in loops, `VBA232` checks explicit key normalization, and `VBA233` catches undefined Scripting comparison constants on late-bound Dictionaries. `VBA234` rejects mutation of the same Collection during `For Each`, while `VBA235` catches direct zero-based indexing. Safe `.Exists` branches, one-operation Collection probes restored immediately with `On Error GoTo 0`, cached key/item arrays, explicit `.Items` value iteration, one-based Collection loops, and `vbBinaryCompare`/`vbTextCompare`/`vbDatabaseCompare` are accepted.
`VBA225` is enabled in batch and real-time analysis and reports resolved cell-by-cell Excel reads, writes, formulas, formatting, lookups, worksheet-function calls, and helper effects inside non-trivial loops; nested-loop context is retained in the message but does not escalate its warning severity. Bulk range operations and statically provable loops of three or fewer iterations are exempt.

`VBA238` is enabled in batch and real-time analysis and reports repeated
loop-invariant Excel member-chain resolution. It normalizes equivalent chains
across whitespace, line continuations, and `With` blocks, ignores expressions
that reference the active loop variable or are only trivial local-variable
access, and suggests extracting the invariant chain into a cached local before
the loop. Constant workbook, worksheet, table, named-range, pivot-table, and
chart lookups are eligible. Use `xlflow:disable-line VBA238`,
`xlflow:disable-next-line VBA238`, or
`[analyze].disabled_rules = ["VBA238"]` for intentional exceptions; the legacy
`detect_loop_invariant_excel_object_resolution` key remains accepted with a
deprecation warning.

`VBA241` is enabled in batch and real-time analysis and reports reachable
`ReDim Preserve` statements in every supported `For`, `For Each`, `While`/`Wend`,
and `Do`/`Loop` form. It reuses the existing dimension parser and compares
dimension-expression variable accesses with all containing loop variables,
including helper expressions such as `Grow(i)`. A single non-nested loop with
loop-invariant dimensions is classified as repeated constant-size reallocation
and may use `information`; loop-variable-dependent growth or nesting depth two
or greater uses `warning`. Suggestions prefer preallocation and otherwise
geometric capacity growth. Fixed arrays and scalar targets remain with the
existing allocation/correctness rules, while `VBA208` retains non-final-
dimension correctness. Use `xlflow:disable-line VBA241`,
`xlflow:disable-next-line VBA241`, or
`[analyze].disabled_rules = ["VBA241"]`; the legacy
`detect_redim_preserve_in_loops` key remains accepted with a deprecation
warning.

`VBA242` is disabled by default. Enable it with
`[analyze].detect_expensive_full_range_operations = true` to report expensive
formula/value assignments, calculation, formatting, find/replace, and sorting
over entire rows, columns, worksheets, or unbounded `UsedRange` expressions.
Outside loops it uses `information`; a reachable loop escalates to `warning`.
Explicit bounded ranges, bounded `Resize`, and bounded `Intersect` forms are
accepted. The rule is non-blocking and inline-suppressible; use
`xlflow:disable-line VBA242`, `xlflow:disable-next-line VBA242`, or
`[analyze].disabled_rules = ["VBA242"]` for intentional whole-range use.

`VBA243` is disabled by default. Enable it with
`[analyze].detect_value2_performance_opportunities = true` to suggest
`Range.Value2` for bulk or repeated `Range.Value` transfers when automatic
Date/Currency coercion is not required. Outside loops it uses `information`;
reachable repeated transfers use `warning`. The rule remains non-blocking and
inline-suppressible; use `xlflow:disable-line VBA243`,
`xlflow:disable-next-line VBA243`, or
`[analyze].disabled_rules = ["VBA243"]` for intentional `Value` semantics.

`VBA244` is enabled by default in batch `analyze`/`check` and reports one
finding per cyclic strongly connected component (SCC), using only uniquely
resolved project-local calls. An SCC is cyclic when it has multiple procedures
or a self-edge. The representative closed witness is selected from canonical
procedure and call-site ordering, so repeated runs are stable even when the
component contains many alternative simple cycles. Ordinary cycles are
`information`; a component containing an event handler, Application-state
mutation, error suppression, workbook acquisition, or VBA file acquisition is
elevated to `warning`. Context is aggregated from all component members and
confirmed edges, while unresolved or ambiguous calls never prove or close a
cycle and uncertainty alone does not elevate severity. The finding location is
the first outgoing edge of the representative witness. JSON adds
`call_cycle.path`, `edges`, `cross_module`, participating `event_handlers`,
dangerous effect evidence, and reachable resolution uncertainty. Use
`xlflow:disable-line VBA244`, `xlflow:disable-next-line VBA244`, or
`[analyze].disabled_rules = ["VBA244"]` for intentional recursion. Set
`[analyze].detect_procedure_call_cycles = false` as the compatibility
configuration key when a project policy disables the rule.

`VBA239` is enabled in batch and real-time analysis and reports procedure-local
SQL construction that combines external input, dynamic identifiers,
locale-sensitive values, manual quoting, or wildcard input before execution.
It keeps `VBA224` as the generic fallback when disabled and does not claim
complete SQL-injection proof. Use `xlflow:disable-line VBA239`,
`xlflow:disable-next-line VBA239`, or `[analyze].disabled_rules = ["VBA239"]`
for intentional exceptions.

`VBA245` is enabled in batch and real-time analysis. It tracks simple path
construction for VBA file statements, FileSystemObject write/delete/copy/move
methods, and workbook `SaveAs`/`SaveCopyAs`. It separates definite hazards
from input-dependent and missing-temporary-cleanup risks in `file_operation`
JSON context, while existence checks remain clean. Use
`xlflow:disable-line VBA245`, `xlflow:disable-next-line VBA245`, or
`[analyze].disabled_rules = ["VBA245"]` for an intentional exception. When
disabled, `VBA224` remains the compatibility fallback for its legacy
destructive-file and SaveAs sinks; non-destructive workbook-open flows remain
under `VBA224`.

`VBA246` and `VBA247` are enabled in batch and real-time analysis for common
early- and late-bound XMLHTTP, ServerXMLHTTP, and WinHTTP clients. `VBA246`
reports plain-HTTP credentials, URL userinfo, authorization logging,
certificate-validation bypass, obsolete TLS, sensitive module constants used
by HTTP, and supported HTTP response -> ADODB.Stream -> launch chains. Its
`http_security` JSON context and redacted nearby source never reproduce a
credential. When enabled it suppresses only the overlapping generic `VBA224`
projection; disabling it restores that fallback.

`VBA247` separately reports ServerXMLHTTP and WinHTTP sends without a timeout
on every reaching path or with a known `0`/`-1` timeout component. Dynamic
timeout values and XMLHTTP are not reported. Its context is
`http_reliability`. Use inline suppression, `[analyze].disabled_rules`,
`detect_unsafe_http_configuration`, or `detect_missing_http_timeout` for
intentional policy exceptions.

`VBA248` is disabled by default. Enable it with the following TOML configuration
to report calls containing
multiple positional `True`/`False` literals. A single positional literal is
reported only when the uniquely resolved target has multiple optional Boolean
parameters; named arguments suppress that single-literal heuristic, and a
conventional single switch such as `overwrite` remains clean. The finding
includes an `opaque_boolean` JSON context and recommends named arguments, an
enum, or separate procedures. Use `xlflow:disable-line VBA248`,
`xlflow:disable-next-line VBA248`, or
`[analyze].disabled_rules = ["VBA248"]` for intentional calls.

```toml
[analyze]
detect_opaque_boolean_arguments = true
```

`VBA250` is enabled by default and reports intentional Excel UI selections
whose active-state preconditions are not proven within the procedure. A
`Workbook.Activate` establishes the workbook, a `Worksheet.Activate`
establishes its parent workbook and worksheet, `Worksheet.Select` requires the
parent workbook, and `Range.Select` requires the owning worksheet. Conditional
activation, unknown calls, and helper-procedure effects remain conservative at
branch joins. Use `detect_unsafe_select_operations`,
`[analyze].disabled_rules = ["VBA250"]`, or an inline suppression for an
intentional exception. `VBA250` is independent of the `VB003` style warning
about avoidable `Select`/`Activate` usage.

```toml
[analyze]
detect_unsafe_select_operations = false
```

`VBA251` is enabled by default and reports typed Excel `Match`, `VLookup`, and
`HLookup` calls that omit the optional match-mode argument. Explicit exact or
approximate values are accepted, and the rule does not assess whether an
explicit approximate lookup is correct for the data. Use
`detect_implicit_approximate_lookups`,
`[analyze].disabled_rules = ["VBA251"]`, or an inline suppression for an
intentional omission.

```toml
[analyze]
detect_implicit_approximate_lookups = false
```

`VBA252` is enabled by default and reports typed
`Excel.WorksheetFunction` member calls that are absent from the complete
generated TypeLib member set. It uses the normal typed member resolver rather
than a hand-written worksheet-function allowlist. Incomplete TypeLib data and
unresolved, late-bound, user-defined, `Object`, or `Variant` receivers remain
silent. Use `detect_unavailable_worksheet_function_members`,
`[analyze].disabled_rules = ["VBA252"]`, or an inline suppression for an
intentional exception.

```toml
[analyze]
detect_unavailable_worksheet_function_members = false
```

`VBA260`, `VBA261`, and `VBA262` are opt-in Excel semantic inspections.
Enable them with `detect_worksheet_string_access`,
`detect_application_worksheet_function_dispatch`, and
`detect_host_bracket_expressions`. `VBA260` is batch-only and requires the
configured OOXML workbook or an explicitly supplied worksheet CodeName
catalog. `VBA261` requires a complete generated Excel TypeLib. `VBA261` and
`VBA262` are available in realtime/LSP analysis.

`VBA253` is disabled by default and reports known implicit, indexed, or
recursive default-member access. It is a high-precision, warning-level,
non-blocking, inline-suppressible procedure-local rule available in batch and
realtime/LSP analysis. Its additive `default_member` JSON context includes the
access `kind`, `binding`, `expected_context`, resolved `member`, and chain
`depth`. Enable it with `detect_implicit_default_member_access = true`; use
`[analyze].disabled_rules = ["VBA253"]`, or an inline suppression for an
intentional implicit access.

`VBA254` is disabled by default. Enable it with
`detect_unbound_default_member_access` to report unbound, late-bound, or
incomplete default-member access at `information` (or configured `warning`)
severity. `VBA255` is also disabled by default; enable `detect_bang_notation`
to report `receiver!name` bang notation at `information` (or configured
`warning`) severity. Both are non-blocking, inline-suppressible,
procedure-local rules available in batch and realtime/LSP analysis. Ambiguous,
stale, curated-only, `Object`, `Variant`, and dynamic type information never
supports `VBA253` or `VBA249`; opt-in `VBA254` may report that uncertainty as
advisory evidence.

Complete default-member failures are owned by `VBA249` with runtime-error
kinds `default_member_required` and `default_member_cycle`; `VBA202` retains
ownership of proven object-use-before-
`Set`/`Nothing` (error 91) cases.

Projects may configure exact development origins:

```toml
[analyze]
development_http_origins = ["http://dev-api.example.test:8080"]
```

Only `http://host[:port]` values without userinfo, a path (including `/`),
query, fragment, or wildcard are accepted. Loopback origins are recognized
automatically. Exact matches suppress only `plain_http_credentials`; they do
not suppress URL credentials, logging, TLS, sensitive-constant, or launch
findings.

`VBA240` is disabled by default and runs only in batch `analyze`/`check` when
`[analyze].detect_risky_module_state = true`. It indexes module-level fields
across standard, class, document, and UserForm modules, follows uniquely
resolved project-local calls from configured and host-event entry points, and
reports structural lifecycle coupling at the declaration. The JSON envelope
also includes informational `analysis_metrics.module_state.fields` and
`analysis_metrics.module_state.procedures` read/write sets. Reader/writer
counts alone do not trigger a finding; use `VBA202` for object use-before-`Set`.

`VBA226` is enabled in batch and real-time analysis and tracks procedure-local `Range.Value` / `Value2` shapes. It reports one-dimensional or scalar assumptions for definite multi-cell ranges, dimensionless bounds, statically provable dimension/order/bounds mistakes, and incompatible known destination ranges. Multi-cell values are modeled as two-dimensional arrays; single-cell values are modeled as scalars. Dynamic, reassigned, and branch-merged shapes remain uncertain, so only unsafe consumption or a statically proven shape mismatch is reported. Use `values(row, column)`, dimension-specific bounds, and a dominating `IsArray` guard for dynamic values when appropriate.

`VBA227` is enabled in batch and real-time analysis and tracks array allocation through the CFG. Fixed arrays start allocated; dynamic arrays start unallocated; `ReDim`, `Erase`, array assignments, and proven project-local array returns update the state, while unknown `Variant` and external values remain conservative. In real-time analysis, array-return summaries are limited to the active document. It reports unsafe `LBound` / `UBound` and indexed access, invalid dimensions or known bounds, fixed-array `ReDim`, incompatible `Erase`, known scalar bound/iterable sources, and impossible constant `ReDim` bounds. Unknown Variant operations remain fail-open. `VBA208` remains the owner of `ReDim Preserve` findings, while object-array missing-`Set` findings remain owned by `VBA101` / `VBA102`. `Range.Value` / `Value2` shape cases remain owned by `VBA226`; use `xlflow:disable-line VBA227`, `xlflow:disable-next-line VBA227`, or `[analyze].disabled_rules = ["VBA227"]` for intentional exceptions.
Compatible array diagnostics read one immutable procedure-local semantic result
for the current analysis revision. It consolidates variable metadata, entry
state, allocation/shape/bounds, operation facts, ReDim transitions, branch
refinements, and proven runtime failures before projecting findings. The
result is shared by batch and realtime analysis but is not retained across
revisions. Rule-specific conservatism remains visible: `VBA227` keeps its
source-line lifecycle policy, `VBA249` reports only deterministic failures,
`VBA241` does not add a CFG walk, and `VBA226` retains its independent
`Range.Value` shape policy.
The shared shape also distinguishes scalar, fixed-array rank,
dynamic-array rank/unknown, `Variant`, and unknown values. Accordingly,
`VBA227` covers statically provable scalar/fixed-array `ReDim`, incompatible
`Erase`, non-array `LBound` / `UBound`, and non-iterable `For Each` sources;
`VB023` remains the control-variable check. Known dynamic arrays are accepted,
while unknown, external, and unresolved `Variant` iterable sources remain
conservative.

`VBA236` owns process-launch safety for VBA `Shell`, `WScript.Shell.Run` /
`Exec`, `Shell.Application.ShellExecute`, and Win32 `ShellExecute` variants.
It separates executable path, ordinary arguments, interpreter command text,
URL/document target, window style, wait flag, and result observation when the
call shape permits. The additive context reports `injection`,
`process_launch`, paired with `tainted_command_text`, `unknown_origin`,
`credential_exposure`, `observability`, or `unquoted_executable_path` risk
kinds. Only known tainted input with a known
origin and role is a potential command-injection claim; unknown input is a
general process-launch warning. Constant command text avoids the
tainted-command-text risk. Quoting a trusted executable path addresses the
unquoted-path risk only; it does not sanitize ordinary arguments or interpreter
command text such as `cmd.exe /c` and PowerShell `-Command`. Independent
credential and observability risks remain visible. For Windows guidance, quote
the complete executable path, avoid interpolated `cmd.exe /c` and PowerShell
`-Command` text, prefer PowerShell `-File` with fixed arguments, and keep
secrets out of command lines. Use `xlflow:disable-line VBA236`,
`xlflow:disable-next-line VBA236`, or `[analyze].disabled_rules = ["VBA236"]`
for intentional exceptions. When retaining the legacy `VBA224` fallback,
disable or suppress both `VBA224` and `VBA236` for a complete process-launch
exception. Generic non-process source-to-sink findings remain owned by
`VBA224`.

`VBA237` follows reachable CFG error outcomes through uniquely resolved
project-local calls and reports the handler, cleanup label, `On Error Resume
Next` statement, or ignored Boolean call result where failure information is
lost. It accepts intentional rethrow, explicit failure or fallback returns,
explicit `Resume`, and narrow checked probes. Ambiguous, unresolved, external,
and dynamic calls remain uncertain and do not create a definitive finding.
Use `xlflow:disable-line VBA237`, `xlflow:disable-next-line VBA237`, or
`[analyze].disabled_rules = ["VBA237"]` for intentional exceptions.

`VBA229` is a realtime and batch compile-equivalent error for unresolved type identifiers in procedure-local `Dim` and `Static ... As <Type>` declarations. It uses the production built-in/host/TypeLib and project-symbol resolver, including enum, class, UserForm, and document-module types, points at the type identifier, cannot be suppressed, and blocks source preflight. When the generated TypeLib manifest is missing, malformed, empty, or otherwise incomplete, lookup misses are left unreported because none of those metadata states proves that a referenced type is absent. Parameters, return types, and module-level declarations are outside the v1 rule scope.

The compile-equivalent `VB052`–`VB054` projections use the same complete
canonical resolver snapshot as batch `lint` and LSP Full diagnostics. They are
quiet for external, built-in, late-bound, dynamic, conditional, partial, or
otherwise incomplete resolution and therefore never turn uncertainty into an
analyzer error.

## JSON Output Example

Standalone `xlflow analyze --json` includes the top-level `analysis_outcome`
after analysis completes. Scripts and agents can branch on it directly.

| `analysis_outcome`  | Status   | Exit code | How to proceed                                        |
| ------------------- | -------- | --------- | ----------------------------------------------------- |
| `clean`             | `ok`     | `0`       | Continue with the next validation step.               |
| `findings`          | `ok`     | `0`       | Review the nonblocking entries in `analysis`.         |
| `blocking_findings` | `failed` | `1`       | Resolve the blocking entries in `analysis` and rerun. |

If configuration, source preflight, or analysis execution fails, the field is
absent. Use `error.code` and the process exit code to diagnose the failure.
Older versions may also omit the field after completed analysis.

A completed run with blocking findings returns the existing `analyze_failed`
error code alongside `analysis_outcome`.

```json
{
  "status": "failed",
  "command": "analyze",
  "error": {
    "code": "analyze_failed",
    "message": "1 analysis finding(s) found"
  },
  "logs": [],
  "analysis": [
    {
      "code": "VBA104",
      "severity": "error",
      "file": "src/modules/Main.bas",
      "module": "Main",
      "procedure": "Run",
      "line": 12,
      "message": "Known Excel object/member mismatch such as Worksheet.DisplayGridlines."
    }
  ],
  "analysis_outcome": "blocking_findings"
}
```

## Related

- [lint](./lint)
- [check](./check)
- [metrics](./metrics)
- [inspect-gui](./inspect-gui)

<!-- xlflow-command-guidance -->

## When to use this command

Use `xlflow analyze` when the task matches the command description above. For a goal-oriented workflow, start with the [How-to guides](../guides/) and return here for exact options.

## Prerequisites

Check the project configuration and run `xlflow doctor --wsl=false --json` before local workbook-backed operations. For Windows execution from WSL, use `xlflow doctor --wsl --json` to check Windows Excel and the bridge before delegated commands. Source and supported saved-file workflows run locally on Linux, WSL and macOS without Excel. Live Excel commands require Windows Excel and VBIDE; WSL delegation requires `--wsl` or `XLFLOW_WSL=1`. Use `--wsl=false` for a local override.

## What this command reads and changes

The command reads the inputs and configuration described in its syntax and examples. Treat source files, the saved workbook, and a live session as separate states; add `--session` when the live workbook is authoritative. Any mutation is reversible only when a backup or explicit session save boundary exists.

## Effect on source-of-truth state

Use `xlflow status --json` before and after the command. A source edit normally requires `push`; a workbook edit normally requires `pull`; a dirty live session requires `save --session` or an intentional discard.

## Common workflows

Combine this command with the relevant [source/workbook/session workflow](../concepts/workbook-session-source), and use `--json` in scripts and agent loops.

## Common failures

Read the structured `error.code`, exit code, and recovery metadata instead of scraping terminal text. The [symptom-oriented troubleshooting guide](../help/troubleshooting) maps installation, execution, session, VS Code, and WSL failures to recovery steps.
