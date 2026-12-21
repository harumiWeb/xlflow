package config

import (
	"errors"
	"fmt"
	"math"
	"net"
	"net/url"
	"os"
	"path/filepath"
	"sort"
	"strconv"
	"strings"
	"unicode"

	"github.com/BurntSushi/toml"
	"github.com/bmatcuk/doublestar/v4"
	excelbridge "github.com/harumiWeb/xlflow/internal/excel/bridge"
	staticrules "github.com/harumiWeb/xlflow/internal/staticanalysis/rules"
	"github.com/harumiWeb/xlflow/internal/vba/conditional"
)

const FileName = "xlflow.toml"

var (
	ErrConfigNotFound     = errors.New("config not found")
	ErrInvalidExcelBridge = errors.New("excel.bridge must be one of auto, dotnet; powershell bridge was removed, use dotnet")
)

type Config struct {
	Project   ProjectConfig    `toml:"project"`
	Excel     ExcelConfig      `toml:"excel"`
	Src       SourceConfig     `toml:"src"`
	VBA       VBAConfig        `toml:"vba"`
	UserForm  UserFormConfig   `toml:"userform"`
	Semantic  SemanticConfig   `toml:"semantic"`
	Build     BuildConfig      `toml:"build"`
	Pack      PackConfig       `toml:"pack"`
	Metrics   MetricsConfig    `toml:"metrics"`
	Backup    BackupConfig     `toml:"backup"`
	Fmt       FmtConfig        `toml:"fmt"`
	Preflight PreflightConfig  `toml:"preflight"`
	Lint      LintConfig       `toml:"lint"`
	Analyze   AnalyzeConfig    `toml:"analyze"`
	Warnings  []map[string]any `toml:"-"`
	// PicturePaths is resolved, command-local source-role metadata. Keys are
	// host-normalized logical absolute paths; never loaded from configuration.
	PicturePaths map[string]bool `toml:"-" json:"-"`
}

type ProjectConfig struct {
	Name  string `toml:"name"`
	Entry string `toml:"entry"`
}

// SemanticConfig records the ordered project reference inventory. Complete
// describes the inventory only; it cannot certify a library's symbol coverage.
type SemanticConfig struct {
	ReferencesComplete bool                `toml:"references_complete"`
	References         []SemanticReference `toml:"references"`
}

type SemanticReference struct {
	Name   string `toml:"name"`
	LibID  string `toml:"libid"`
	Major  int    `toml:"major"`
	Minor  int    `toml:"minor"`
	LCID   int    `toml:"lcid"`
	Broken bool   `toml:"broken"`
}

type ExcelConfig struct {
	Path          string `toml:"path"`
	Visible       bool   `toml:"visible"`
	DisplayAlerts bool   `toml:"display_alerts"`
	Bridge        string `toml:"bridge"`
}

type SourceConfig struct {
	Modules  string `toml:"modules"`
	Classes  string `toml:"classes"`
	Forms    string `toml:"forms"`
	Workbook string `toml:"workbook"`
}

type VBAConfig struct {
	Folders                 bool                 `toml:"folders"`
	FolderAnnotation        string               `toml:"folder_annotation"`
	DefaultComponentFolders bool                 `toml:"default_component_folders"`
	ConditionalConstants    map[string]string    `toml:"conditional_constants"`
	LineNumbers             VBALineNumbersConfig `toml:"line_numbers"`
}

// VBALineNumbersConfig controls temporary Erl-compatible instrumentation used
// only while source is imported into an Excel workbook.
type VBALineNumbersConfig struct {
	Enabled bool `toml:"enabled"`
}

type UserFormConfig struct {
	CodeSource string `toml:"code_source"`
}

// BuildConfig controls release-build source selection. It is intentionally
// separate from push, which always synchronizes the complete source tree.
type BuildConfig struct {
	Exclude []string `toml:"exclude"`
}

// PackConfig controls pure-Go workbook artifact generation.
type PackConfig struct {
	UserFormTopology string          `toml:"userform_topology"`
	Blank            BlankPackConfig `toml:"blank"`
}

// BlankPackConfig controls text encoding for template-free VBA projects.
type BlankPackConfig struct {
	CodePage uint16 `toml:"code_page"`
}

// MetricsConfig controls procedure-complexity metric collection. It is kept
// separate from BuildConfig because metric collection and release-build source
// selection have different scopes and consumers.
type MetricsConfig struct {
	Exclude    []string       `toml:"exclude"`
	Thresholds Thresholds     `toml:"thresholds"`
	Hotspots   HotspotsConfig `toml:"hotspots"`
}

// HotspotsConfig controls optional hotspot ranking in the metrics command.
// A zero top-N or score threshold disables the corresponding limit. Score
// thresholds are expressed as percentages in the inclusive range 1..100.
type HotspotsConfig struct {
	ProcedureTopN           int     `toml:"procedure_top_n"`
	ModuleTopN              int     `toml:"module_top_n"`
	ProcedureScoreThreshold float64 `toml:"procedure_score_threshold"`
	ModuleScoreThreshold    float64 `toml:"module_score_threshold"`
}

// Thresholds contains optional procedure metric limits. A zero value disables
// the corresponding threshold; positive values are evaluated as strict upper
// bounds by the metrics command.
//
// The field names intentionally mirror the JSON metric names while TOML tags
// preserve the snake_case configuration contract.
type Thresholds struct {
	CyclomaticComplexity int `toml:"cyclomatic_complexity"`
	MaxNestingDepth      int `toml:"max_nesting_depth"`
	StatementCount       int `toml:"statement_count"`
	SourceLineCount      int `toml:"source_line_count"`
	BranchCount          int `toml:"branch_count"`
	LoopCount            int `toml:"loop_count"`
	GoToCount            int `toml:"goto_count"`
	ExitPointCount       int `toml:"exit_point_count"`
	ParameterCount       int `toml:"parameter_count"`
	ByRefParameterCount  int `toml:"byref_parameter_count"`
	LocalVariableCount   int `toml:"local_variable_count"`
	CallFanOut           int `toml:"call_fan_out"`
}

// MetricsThresholds is retained as a descriptive alias for callers that
// prefer to qualify the threshold type. The TOML contract uses [metrics.thresholds].
type MetricsThresholds = Thresholds

type BackupConfig struct {
	Retention BackupRetentionConfig `toml:"retention"`
}

type BackupRetentionConfig struct {
	Enabled        bool `toml:"enabled"`
	MaxCount       int  `toml:"max_count"`
	MaxAgeDays     int  `toml:"max_age_days"`
	MinKeep        int  `toml:"min_keep"`
	MaxTotalSizeMB int  `toml:"max_total_size_mb"`
}

type FmtConfig struct {
	OperatorSpacing    bool `toml:"operator_spacing"`
	DeclarationSpacing bool `toml:"declaration_spacing"`
	KeywordCasing      bool `toml:"keyword_casing"`
	BuiltinCasing      bool `toml:"builtin_casing"`
}

type PreflightConfig struct {
	AllowedDiagnostics []string `toml:"allowed_diagnostics"`
}

type LintConfig struct {
	DisabledRules                   []string                    `toml:"disabled_rules"`
	RequireOptionExplicit           bool                        `toml:"require_option_explicit"`
	ForbidSelect                    bool                        `toml:"forbid_select"`
	ForbidActivate                  bool                        `toml:"forbid_activate"`
	ForbidOnErrorResumeNext         bool                        `toml:"forbid_on_error_resume_next"`
	DetectImplicitVariant           bool                        `toml:"detect_implicit_variant"`
	ForbidPublicModuleFields        bool                        `toml:"forbid_public_module_fields"`
	ForbidInteractiveInput          bool                        `toml:"forbid_interactive_input"`
	DetectScopeShadowing            bool                        `toml:"detect_scope_shadowing"`
	DetectMultipleDeclaratorClarity bool                        `toml:"detect_multiple_declarator_clarity"`
	DetectUnusedLocalVariables      bool                        `toml:"detect_unused_local_variables"`
	DetectUnusedPrivateProcedures   bool                        `toml:"detect_unused_private_procedures"`
	DetectConfusingCallSyntax       bool                        `toml:"detect_confusing_call_syntax"`
	DetectForEachControlType        bool                        `toml:"detect_for_each_control_type"`
	DetectDangerousResume           bool                        `toml:"detect_dangerous_resume"`
	DetectNestedWithAmbiguity       bool                        `toml:"detect_nested_with_ambiguity"`
	DetectEmptyIf                   bool                        `toml:"detect_empty_if"`
	DetectEmptyElse                 bool                        `toml:"detect_empty_else"`
	DetectEmptyCase                 bool                        `toml:"detect_empty_case"`
	DetectEmptyFor                  bool                        `toml:"detect_empty_for"`
	DetectEmptyForEach              bool                        `toml:"detect_empty_for_each"`
	DetectEmptyDo                   bool                        `toml:"detect_empty_do"`
	DetectEmptyWhile                bool                        `toml:"detect_empty_while"`
	DetectEmptyProcedure            bool                        `toml:"detect_empty_procedure"`
	DetectEmptyModule               bool                        `toml:"detect_empty_module"`
	DetectLegacyCall                bool                        `toml:"detect_legacy_call"`
	DetectRemComment                bool                        `toml:"detect_rem_comment"`
	DetectErrorStatement            bool                        `toml:"detect_error_statement"`
	DetectGlobalDeclaration         bool                        `toml:"detect_global_declaration"`
	DetectLetAssignment             bool                        `toml:"detect_let_assignment"`
	DetectIdentifierTypeSuffix      bool                        `toml:"detect_identifier_type_suffix"`
	DetectWhileWend                 bool                        `toml:"detect_while_wend"`
	DetectDefType                   bool                        `toml:"detect_def_type"`
	DetectRedundantStepOne          bool                        `toml:"detect_redundant_step_one"`
	RequireExplicitStep             bool                        `toml:"require_explicit_step"`
	DetectRedundantOptionBaseZero   bool                        `toml:"detect_redundant_option_base_zero"`
	DetectModuleDim                 bool                        `toml:"detect_module_dim"`
	DetectImplicitPublic            bool                        `toml:"detect_implicit_public"`
	DetectMultipleDeclarations      bool                        `toml:"detect_multiple_declarations"`
	DetectUnusedLabels              bool                        `toml:"detect_unused_labels"`
	DetectStopStatement             bool                        `toml:"detect_stop_statement"`
	DetectOnLocalError              bool                        `toml:"detect_on_local_error"`
	ProcedureNameConstant           ProcedureNameConstantConfig `toml:"procedure_name_constant"`
}

// ProcedureNameConstantConfig controls the opt-in check that keeps a local
// procedure-name constant aligned with its enclosing VBA procedure.
type ProcedureNameConstantConfig struct {
	Enabled      bool   `toml:"enabled"`
	ConstantName string `toml:"constant_name"`
}

type AnalyzeConfig struct {
	DisabledRules                             []string `toml:"disabled_rules"`
	DetectRangeFindNothingCheck               bool     `toml:"detect_range_find_nothing_check"`
	DetectObjectUseBeforeSet                  bool     `toml:"detect_object_use_before_set"`
	DetectApplicationStateRestore             bool     `toml:"detect_application_state_restore"`
	DetectErrorHandlerFallthrough             bool     `toml:"detect_error_handler_fallthrough"`
	ForbidUnqualifiedExcelObjects             bool     `toml:"forbid_unqualified_excel_objects"`
	DetectByRefArgumentMismatch               bool     `toml:"detect_byref_argument_mismatch"`
	DetectDictionaryCollectionGuard           bool     `toml:"detect_dictionary_collection_guard"`
	DetectRedimPreserveDimension              bool     `toml:"detect_redim_preserve_dimension"`
	DetectObjectArrayComparison               bool     `toml:"detect_object_array_comparison"`
	DetectFunctionReturnPath                  bool     `toml:"detect_function_return_path"`
	DetectExcelObjectMemberMismatch           bool     `toml:"detect_excel_object_member_mismatch"`
	DetectNonShortCircuitObjectGuard          bool     `toml:"detect_non_short_circuit_object_guard"`
	DetectDictionaryIterationValueUsage       bool     `toml:"detect_dictionary_iteration_value_usage"`
	DetectLeakedOnErrorResumeNextScopes       bool     `toml:"detect_leaked_on_error_resume_next_scopes"`
	DetectStatefulExcelCallArguments          bool     `toml:"detect_stateful_excel_call_arguments"`
	DetectWorksheetRootMismatch               bool     `toml:"detect_worksheet_root_mismatch"`
	DetectUnstableLastRowPatterns             bool     `toml:"detect_unstable_last_row_patterns"`
	DetectExcelAPIFailureContracts            bool     `toml:"detect_excel_api_failure_contracts"`
	DetectImplicitApproximateLookups          bool     `toml:"detect_implicit_approximate_lookups"`
	DetectResourceLeaks                       bool     `toml:"detect_resource_leaks"`
	DetectEventHandlerReentry                 bool     `toml:"detect_event_handler_reentry"`
	DetectApplicationStateCallEffects         bool     `toml:"detect_application_state_call_effects"`
	DetectHardcodedSecrets                    bool     `toml:"detect_hardcoded_secrets"`
	DetectPublicAPITypeSafety                 bool     `toml:"detect_public_api_type_safety"`
	DetectUntrustedDataFlow                   bool     `toml:"detect_untrusted_data_flow"`
	DetectExcelCellAccessInLoops              bool     `toml:"detect_excel_cell_access_in_loops"`
	DetectRangeValueArrayShape                bool     `toml:"detect_range_value_array_shape"`
	DetectArrayLifecycleSafety                bool     `toml:"detect_array_lifecycle_safety"`
	DetectDictionaryCompareModeOrder          bool     `toml:"detect_dictionary_compare_mode_order"`
	DetectDictionaryLoopMaterialization       bool     `toml:"detect_dictionary_loop_materialization"`
	DetectDictionaryKeyNormalization          bool     `toml:"detect_dictionary_key_normalization"`
	DetectLateBoundDictionaryConstants        bool     `toml:"detect_late_bound_dictionary_constants"`
	DetectCollectionIterationMutation         bool     `toml:"detect_collection_iteration_mutation"`
	DetectCollectionIndexOrigin               bool     `toml:"detect_collection_index_origin"`
	DetectUnsafeCommandConstruction           bool     `toml:"detect_unsafe_command_construction"`
	DetectErrorSuppressionPropagation         bool     `toml:"detect_error_suppression_propagation"`
	DetectLoopInvariantExcelObjectResolution  bool     `toml:"detect_loop_invariant_excel_object_resolution"`
	DetectUnsafeSQLConstruction               bool     `toml:"detect_unsafe_sql_construction"`
	DetectRiskyModuleState                    bool     `toml:"detect_risky_module_state"`
	DetectRedimPreserveInLoops                bool     `toml:"detect_redim_preserve_in_loops"`
	DetectExpensiveFullRangeOperations        bool     `toml:"detect_expensive_full_range_operations"`
	DetectValue2PerformanceOpportunities      bool     `toml:"detect_value2_performance_opportunities"`
	DetectProcedureCallCycles                 bool     `toml:"detect_procedure_call_cycles"`
	DetectUnsafeFilePath                      bool     `toml:"detect_unsafe_file_path"`
	DetectUnsafeHTTPConfiguration             bool     `toml:"detect_unsafe_http_configuration"`
	DetectMissingHTTPTimeout                  bool     `toml:"detect_missing_http_timeout"`
	DetectOpaqueBooleanArguments              bool     `toml:"detect_opaque_boolean_arguments"`
	DetectDeterministicRuntimeErrors          bool     `toml:"detect_deterministic_runtime_errors"`
	DetectUnsafeSelectOperations              bool     `toml:"detect_unsafe_select_operations"`
	DetectUnavailableWorksheetFunctionMembers bool     `toml:"detect_unavailable_worksheet_function_members"`
	DetectImplicitDefaultMemberAccess         bool     `toml:"detect_implicit_default_member_access"`
	DetectUnboundDefaultMemberAccess          bool     `toml:"detect_unbound_default_member_access"`
	DetectBangNotation                        bool     `toml:"detect_bang_notation"`
	DetectDeadStores                          bool     `toml:"detect_dead_stores"`
	DetectDiscardedFunctionReturn             bool     `toml:"detect_discarded_function_return"`
	DetectFunctionReturnAlwaysDiscarded       bool     `toml:"detect_function_return_always_discarded"`
	DetectUnreachableSelectCase               bool     `toml:"detect_unreachable_select_case"`
	DetectWorksheetStringAccess               bool     `toml:"detect_worksheet_string_access"`
	DetectApplicationWorksheetFunction        bool     `toml:"detect_application_worksheet_function_dispatch"`
	DetectHostBracketExpressions              bool     `toml:"detect_host_bracket_expressions"`
	DetectUnusedParameters                    bool     `toml:"detect_unused_parameters"`
	DetectUnusedPrivateConstants              bool     `toml:"detect_unused_private_constants"`
	DetectUnusedUDTMembers                    bool     `toml:"detect_unused_udt_members"`
	DetectNeverAssignedVariables              bool     `toml:"detect_never_assigned_variables"`
	DetectUnassignedVariableUsage             bool     `toml:"detect_unassigned_variable_usage"`
	DetectUdfCellReferenceNames               bool     `toml:"detect_udf_cell_reference_names"`
	DetectOptionBaseArrayInconsistency        bool     `toml:"detect_option_base_array_inconsistency"`
	DetectOptionBaseParamArrayInconsistency   bool     `toml:"detect_option_base_paramarray_inconsistency"`
	DetectPublicMemberUnderscoreNames         bool     `toml:"detect_public_member_underscore_names"`
	DetectDocumentModulePublicEnum            bool     `toml:"detect_document_module_public_enum"`
	DetectWriteOnlyProperty                   bool     `toml:"detect_write_only_property"`
	DetectPublicInterfaceEventMembers         bool     `toml:"detect_public_interface_event_members"`
	DetectPredeclaredInstanceAccess           bool     `toml:"detect_predeclared_instance_access"`
	DetectInvalidIsMissingUsage               bool     `toml:"detect_invalid_ismissing_usage"`
	DetectImplicitByRefParameters             bool     `toml:"detect_implicit_byref_parameters"`
	DetectAssignedByValParameters             bool     `toml:"detect_assigned_byval_parameters"`
	DetectByRefParametersCanBeByVal           bool     `toml:"detect_byref_parameters_can_be_byval"`
	DetectMisleadingPropertyValueByRef        bool     `toml:"detect_misleading_property_value_byref"`
	DetectRedundantByRefModifiers             bool     `toml:"detect_redundant_byref_modifiers"`
	DevelopmentHTTPOrigins                    []string `toml:"development_http_origins"`
}

type lintRuleAdapter struct {
	Get func(LintConfig) bool
	Set func(*LintConfig, bool)
}

type analyzeRuleAdapter struct {
	Get func(AnalyzeConfig) bool
	Set func(*AnalyzeConfig, bool)
}

// lintRuleConfig and analyzeRuleConfig are derived views. Rule identity,
// defaults, and configuration keys are owned by the shared registry; only the
// config-type-specific accessors remain here.
type lintRuleConfig struct {
	ID      string
	Key     string
	Default bool
	lintRuleAdapter
}

type analyzeRuleConfig struct {
	ID      string
	Key     string
	Default bool
	analyzeRuleAdapter
}

var lintRuleAdapters = map[string]lintRuleAdapter{
	"VB001": {Get: func(c LintConfig) bool { return c.RequireOptionExplicit }, Set: func(c *LintConfig, v bool) { c.RequireOptionExplicit = v }},
	"VB002": {Get: func(c LintConfig) bool { return c.ForbidSelect }, Set: func(c *LintConfig, v bool) { c.ForbidSelect = v }},
	"VB003": {Get: func(c LintConfig) bool { return c.ForbidActivate }, Set: func(c *LintConfig, v bool) { c.ForbidActivate = v }},
	"VB004": {Get: func(c LintConfig) bool { return c.ForbidOnErrorResumeNext }, Set: func(c *LintConfig, v bool) { c.ForbidOnErrorResumeNext = v }},
	"VB005": {Get: func(c LintConfig) bool { return c.DetectImplicitVariant }, Set: func(c *LintConfig, v bool) { c.DetectImplicitVariant = v }},
	"VB006": {Get: func(c LintConfig) bool { return c.ForbidPublicModuleFields }, Set: func(c *LintConfig, v bool) { c.ForbidPublicModuleFields = v }},
	"VB007": {Get: func(c LintConfig) bool { return c.ForbidInteractiveInput }, Set: func(c *LintConfig, v bool) { c.ForbidInteractiveInput = v }},
	"VB018": {Get: func(c LintConfig) bool { return c.DetectScopeShadowing }, Set: func(c *LintConfig, v bool) { c.DetectScopeShadowing = v }},
	"VB019": {Get: func(c LintConfig) bool { return c.DetectMultipleDeclaratorClarity }, Set: func(c *LintConfig, v bool) { c.DetectMultipleDeclaratorClarity = v }},
	"VB020": {Get: func(c LintConfig) bool { return c.DetectUnusedLocalVariables }, Set: func(c *LintConfig, v bool) { c.DetectUnusedLocalVariables = v }},
	"VB021": {Get: func(c LintConfig) bool { return c.DetectUnusedPrivateProcedures }, Set: func(c *LintConfig, v bool) { c.DetectUnusedPrivateProcedures = v }},
	"VB022": {Get: func(c LintConfig) bool { return c.DetectConfusingCallSyntax }, Set: func(c *LintConfig, v bool) { c.DetectConfusingCallSyntax = v }},
	"VB023": {Get: func(c LintConfig) bool { return c.DetectForEachControlType }, Set: func(c *LintConfig, v bool) { c.DetectForEachControlType = v }},
	"VB026": {Get: func(c LintConfig) bool { return c.DetectDangerousResume }, Set: func(c *LintConfig, v bool) { c.DetectDangerousResume = v }},
	"VB027": {Get: func(c LintConfig) bool { return c.DetectNestedWithAmbiguity }, Set: func(c *LintConfig, v bool) { c.DetectNestedWithAmbiguity = v }},
	"VB067": {Get: func(c LintConfig) bool { return c.DetectEmptyIf }, Set: func(c *LintConfig, v bool) { c.DetectEmptyIf = v }},
	"VB068": {Get: func(c LintConfig) bool { return c.DetectEmptyElse }, Set: func(c *LintConfig, v bool) { c.DetectEmptyElse = v }},
	"VB069": {Get: func(c LintConfig) bool { return c.DetectEmptyCase }, Set: func(c *LintConfig, v bool) { c.DetectEmptyCase = v }},
	"VB070": {Get: func(c LintConfig) bool { return c.DetectEmptyFor }, Set: func(c *LintConfig, v bool) { c.DetectEmptyFor = v }},
	"VB071": {Get: func(c LintConfig) bool { return c.DetectEmptyForEach }, Set: func(c *LintConfig, v bool) { c.DetectEmptyForEach = v }},
	"VB072": {Get: func(c LintConfig) bool { return c.DetectEmptyDo }, Set: func(c *LintConfig, v bool) { c.DetectEmptyDo = v }},
	"VB073": {Get: func(c LintConfig) bool { return c.DetectEmptyWhile }, Set: func(c *LintConfig, v bool) { c.DetectEmptyWhile = v }},
	"VB074": {Get: func(c LintConfig) bool { return c.DetectEmptyProcedure }, Set: func(c *LintConfig, v bool) { c.DetectEmptyProcedure = v }},
	"VB075": {Get: func(c LintConfig) bool { return c.DetectEmptyModule }, Set: func(c *LintConfig, v bool) { c.DetectEmptyModule = v }},
	"VB076": {Get: func(c LintConfig) bool { return c.DetectLegacyCall }, Set: func(c *LintConfig, v bool) { c.DetectLegacyCall = v }},
	"VB077": {Get: func(c LintConfig) bool { return c.DetectRemComment }, Set: func(c *LintConfig, v bool) { c.DetectRemComment = v }},
	"VB078": {Get: func(c LintConfig) bool { return c.DetectErrorStatement }, Set: func(c *LintConfig, v bool) { c.DetectErrorStatement = v }},
	"VB079": {Get: func(c LintConfig) bool { return c.DetectGlobalDeclaration }, Set: func(c *LintConfig, v bool) { c.DetectGlobalDeclaration = v }},
	"VB080": {Get: func(c LintConfig) bool { return c.DetectLetAssignment }, Set: func(c *LintConfig, v bool) { c.DetectLetAssignment = v }},
	"VB081": {Get: func(c LintConfig) bool { return c.DetectIdentifierTypeSuffix }, Set: func(c *LintConfig, v bool) { c.DetectIdentifierTypeSuffix = v }},
	"VB082": {Get: func(c LintConfig) bool { return c.DetectWhileWend }, Set: func(c *LintConfig, v bool) { c.DetectWhileWend = v }},
	"VB083": {Get: func(c LintConfig) bool { return c.DetectDefType }, Set: func(c *LintConfig, v bool) { c.DetectDefType = v }},
	"VB084": {Get: func(c LintConfig) bool { return c.DetectRedundantStepOne }, Set: func(c *LintConfig, v bool) { c.DetectRedundantStepOne = v }},
	"VB085": {Get: func(c LintConfig) bool { return c.RequireExplicitStep }, Set: func(c *LintConfig, v bool) { c.RequireExplicitStep = v }},
	"VB086": {Get: func(c LintConfig) bool { return c.DetectRedundantOptionBaseZero }, Set: func(c *LintConfig, v bool) { c.DetectRedundantOptionBaseZero = v }},
	"VB087": {Get: func(c LintConfig) bool { return c.DetectModuleDim }, Set: func(c *LintConfig, v bool) { c.DetectModuleDim = v }},
	"VB088": {Get: func(c LintConfig) bool { return c.DetectImplicitPublic }, Set: func(c *LintConfig, v bool) { c.DetectImplicitPublic = v }},
	"VB089": {Get: func(c LintConfig) bool { return c.DetectMultipleDeclarations }, Set: func(c *LintConfig, v bool) { c.DetectMultipleDeclarations = v }},
	"VB090": {Get: func(c LintConfig) bool { return c.DetectUnusedLabels }, Set: func(c *LintConfig, v bool) { c.DetectUnusedLabels = v }},
	"VB091": {Get: func(c LintConfig) bool { return c.DetectStopStatement }, Set: func(c *LintConfig, v bool) { c.DetectStopStatement = v }},
	"VB092": {Get: func(c LintConfig) bool { return c.DetectOnLocalError }, Set: func(c *LintConfig, v bool) { c.DetectOnLocalError = v }},
	"VB044": {Get: func(c LintConfig) bool { return c.ProcedureNameConstant.Enabled }, Set: func(c *LintConfig, v bool) { c.ProcedureNameConstant.Enabled = v }},
}

var analyzeRuleAdapters = map[string]analyzeRuleAdapter{
	"VBA201": {Get: func(c AnalyzeConfig) bool { return c.DetectRangeFindNothingCheck }, Set: func(c *AnalyzeConfig, v bool) { c.DetectRangeFindNothingCheck = v }},
	"VBA202": {Get: func(c AnalyzeConfig) bool { return c.DetectObjectUseBeforeSet }, Set: func(c *AnalyzeConfig, v bool) { c.DetectObjectUseBeforeSet = v }},
	"VBA203": {Get: func(c AnalyzeConfig) bool { return c.DetectApplicationStateRestore }, Set: func(c *AnalyzeConfig, v bool) { c.DetectApplicationStateRestore = v }},
	"VBA204": {Get: func(c AnalyzeConfig) bool { return c.DetectErrorHandlerFallthrough }, Set: func(c *AnalyzeConfig, v bool) { c.DetectErrorHandlerFallthrough = v }},
	"VBA205": {Get: func(c AnalyzeConfig) bool { return c.ForbidUnqualifiedExcelObjects }, Set: func(c *AnalyzeConfig, v bool) { c.ForbidUnqualifiedExcelObjects = v }},
	"VBA206": {Get: func(c AnalyzeConfig) bool { return c.DetectByRefArgumentMismatch }, Set: func(c *AnalyzeConfig, v bool) { c.DetectByRefArgumentMismatch = v }},
	"VBA207": {Get: func(c AnalyzeConfig) bool { return c.DetectDictionaryCollectionGuard }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDictionaryCollectionGuard = v }},
	"VBA208": {Get: func(c AnalyzeConfig) bool { return c.DetectRedimPreserveDimension }, Set: func(c *AnalyzeConfig, v bool) { c.DetectRedimPreserveDimension = v }},
	"VBA209": {Get: func(c AnalyzeConfig) bool { return c.DetectObjectArrayComparison }, Set: func(c *AnalyzeConfig, v bool) { c.DetectObjectArrayComparison = v }},
	"VBA210": {Get: func(c AnalyzeConfig) bool { return c.DetectFunctionReturnPath }, Set: func(c *AnalyzeConfig, v bool) { c.DetectFunctionReturnPath = v }},
	"VBA211": {Get: func(c AnalyzeConfig) bool { return c.DetectExcelObjectMemberMismatch }, Set: func(c *AnalyzeConfig, v bool) { c.DetectExcelObjectMemberMismatch = v }},
	"VBA212": {Get: func(c AnalyzeConfig) bool { return c.DetectNonShortCircuitObjectGuard }, Set: func(c *AnalyzeConfig, v bool) { c.DetectNonShortCircuitObjectGuard = v }},
	"VBA213": {Get: func(c AnalyzeConfig) bool { return c.DetectDictionaryIterationValueUsage }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDictionaryIterationValueUsage = v }},
	"VBA214": {Get: func(c AnalyzeConfig) bool { return c.DetectLeakedOnErrorResumeNextScopes }, Set: func(c *AnalyzeConfig, v bool) { c.DetectLeakedOnErrorResumeNextScopes = v }},
	"VBA215": {Get: func(c AnalyzeConfig) bool { return c.DetectStatefulExcelCallArguments }, Set: func(c *AnalyzeConfig, v bool) { c.DetectStatefulExcelCallArguments = v }},
	"VBA216": {Get: func(c AnalyzeConfig) bool { return c.DetectWorksheetRootMismatch }, Set: func(c *AnalyzeConfig, v bool) { c.DetectWorksheetRootMismatch = v }},
	"VBA217": {Get: func(c AnalyzeConfig) bool { return c.DetectUnstableLastRowPatterns }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnstableLastRowPatterns = v }},
	"VBA218": {Get: func(c AnalyzeConfig) bool { return c.DetectExcelAPIFailureContracts }, Set: func(c *AnalyzeConfig, v bool) { c.DetectExcelAPIFailureContracts = v }},
	"VBA251": {Get: func(c AnalyzeConfig) bool { return c.DetectImplicitApproximateLookups }, Set: func(c *AnalyzeConfig, v bool) { c.DetectImplicitApproximateLookups = v }},
	"VBA219": {Get: func(c AnalyzeConfig) bool { return c.DetectResourceLeaks }, Set: func(c *AnalyzeConfig, v bool) { c.DetectResourceLeaks = v }},
	"VBA220": {Get: func(c AnalyzeConfig) bool { return c.DetectEventHandlerReentry }, Set: func(c *AnalyzeConfig, v bool) { c.DetectEventHandlerReentry = v }},
	"VBA221": {Get: func(c AnalyzeConfig) bool { return c.DetectApplicationStateCallEffects }, Set: func(c *AnalyzeConfig, v bool) { c.DetectApplicationStateCallEffects = v }},
	"VBA222": {Get: func(c AnalyzeConfig) bool { return c.DetectPublicAPITypeSafety }, Set: func(c *AnalyzeConfig, v bool) { c.DetectPublicAPITypeSafety = v }},
	"VBA223": {Get: func(c AnalyzeConfig) bool { return c.DetectHardcodedSecrets }, Set: func(c *AnalyzeConfig, v bool) { c.DetectHardcodedSecrets = v }},
	"VBA224": {Get: func(c AnalyzeConfig) bool { return c.DetectUntrustedDataFlow }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUntrustedDataFlow = v }},
	"VBA225": {Get: func(c AnalyzeConfig) bool { return c.DetectExcelCellAccessInLoops }, Set: func(c *AnalyzeConfig, v bool) { c.DetectExcelCellAccessInLoops = v }},
	"VBA226": {Get: func(c AnalyzeConfig) bool { return c.DetectRangeValueArrayShape }, Set: func(c *AnalyzeConfig, v bool) { c.DetectRangeValueArrayShape = v }},
	"VBA227": {Get: func(c AnalyzeConfig) bool { return c.DetectArrayLifecycleSafety }, Set: func(c *AnalyzeConfig, v bool) { c.DetectArrayLifecycleSafety = v }},
	"VBA230": {Get: func(c AnalyzeConfig) bool { return c.DetectDictionaryCompareModeOrder }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDictionaryCompareModeOrder = v }},
	"VBA231": {Get: func(c AnalyzeConfig) bool { return c.DetectDictionaryLoopMaterialization }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDictionaryLoopMaterialization = v }},
	"VBA232": {Get: func(c AnalyzeConfig) bool { return c.DetectDictionaryKeyNormalization }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDictionaryKeyNormalization = v }},
	"VBA233": {Get: func(c AnalyzeConfig) bool { return c.DetectLateBoundDictionaryConstants }, Set: func(c *AnalyzeConfig, v bool) { c.DetectLateBoundDictionaryConstants = v }},
	"VBA234": {Get: func(c AnalyzeConfig) bool { return c.DetectCollectionIterationMutation }, Set: func(c *AnalyzeConfig, v bool) { c.DetectCollectionIterationMutation = v }},
	"VBA235": {Get: func(c AnalyzeConfig) bool { return c.DetectCollectionIndexOrigin }, Set: func(c *AnalyzeConfig, v bool) { c.DetectCollectionIndexOrigin = v }},
	"VBA236": {Get: func(c AnalyzeConfig) bool { return c.DetectUnsafeCommandConstruction }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnsafeCommandConstruction = v }},
	"VBA237": {Get: func(c AnalyzeConfig) bool { return c.DetectErrorSuppressionPropagation }, Set: func(c *AnalyzeConfig, v bool) { c.DetectErrorSuppressionPropagation = v }},
	"VBA238": {Get: func(c AnalyzeConfig) bool { return c.DetectLoopInvariantExcelObjectResolution }, Set: func(c *AnalyzeConfig, v bool) { c.DetectLoopInvariantExcelObjectResolution = v }},
	"VBA239": {Get: func(c AnalyzeConfig) bool { return c.DetectUnsafeSQLConstruction }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnsafeSQLConstruction = v }},
	"VBA240": {Get: func(c AnalyzeConfig) bool { return c.DetectRiskyModuleState }, Set: func(c *AnalyzeConfig, v bool) { c.DetectRiskyModuleState = v }},
	"VBA241": {Get: func(c AnalyzeConfig) bool { return c.DetectRedimPreserveInLoops }, Set: func(c *AnalyzeConfig, v bool) { c.DetectRedimPreserveInLoops = v }},
	"VBA242": {Get: func(c AnalyzeConfig) bool { return c.DetectExpensiveFullRangeOperations }, Set: func(c *AnalyzeConfig, v bool) { c.DetectExpensiveFullRangeOperations = v }},
	"VBA243": {Get: func(c AnalyzeConfig) bool { return c.DetectValue2PerformanceOpportunities }, Set: func(c *AnalyzeConfig, v bool) { c.DetectValue2PerformanceOpportunities = v }},
	"VBA244": {Get: func(c AnalyzeConfig) bool { return c.DetectProcedureCallCycles }, Set: func(c *AnalyzeConfig, v bool) { c.DetectProcedureCallCycles = v }},
	"VBA245": {Get: func(c AnalyzeConfig) bool { return c.DetectUnsafeFilePath }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnsafeFilePath = v }},
	"VBA246": {Get: func(c AnalyzeConfig) bool { return c.DetectUnsafeHTTPConfiguration }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnsafeHTTPConfiguration = v }},
	"VBA247": {Get: func(c AnalyzeConfig) bool { return c.DetectMissingHTTPTimeout }, Set: func(c *AnalyzeConfig, v bool) { c.DetectMissingHTTPTimeout = v }},
	"VBA248": {Get: func(c AnalyzeConfig) bool { return c.DetectOpaqueBooleanArguments }, Set: func(c *AnalyzeConfig, v bool) { c.DetectOpaqueBooleanArguments = v }},
	"VBA249": {Get: func(c AnalyzeConfig) bool { return c.DetectDeterministicRuntimeErrors }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDeterministicRuntimeErrors = v }},
	"VBA250": {Get: func(c AnalyzeConfig) bool { return c.DetectUnsafeSelectOperations }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnsafeSelectOperations = v }},
	"VBA252": {Get: func(c AnalyzeConfig) bool { return c.DetectUnavailableWorksheetFunctionMembers }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnavailableWorksheetFunctionMembers = v }},
	"VBA253": {Get: func(c AnalyzeConfig) bool { return c.DetectImplicitDefaultMemberAccess }, Set: func(c *AnalyzeConfig, v bool) { c.DetectImplicitDefaultMemberAccess = v }},
	"VBA254": {Get: func(c AnalyzeConfig) bool { return c.DetectUnboundDefaultMemberAccess }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnboundDefaultMemberAccess = v }},
	"VBA255": {Get: func(c AnalyzeConfig) bool { return c.DetectBangNotation }, Set: func(c *AnalyzeConfig, v bool) { c.DetectBangNotation = v }},
	"VBA256": {Get: func(c AnalyzeConfig) bool { return c.DetectDeadStores }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDeadStores = v }},
	"VBA257": {Get: func(c AnalyzeConfig) bool { return c.DetectDiscardedFunctionReturn }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDiscardedFunctionReturn = v }},
	"VBA258": {Get: func(c AnalyzeConfig) bool { return c.DetectFunctionReturnAlwaysDiscarded }, Set: func(c *AnalyzeConfig, v bool) { c.DetectFunctionReturnAlwaysDiscarded = v }},
	"VBA259": {Get: func(c AnalyzeConfig) bool { return c.DetectUnreachableSelectCase }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnreachableSelectCase = v }},
	"VBA260": {Get: func(c AnalyzeConfig) bool { return c.DetectWorksheetStringAccess }, Set: func(c *AnalyzeConfig, v bool) { c.DetectWorksheetStringAccess = v }},
	"VBA261": {Get: func(c AnalyzeConfig) bool { return c.DetectApplicationWorksheetFunction }, Set: func(c *AnalyzeConfig, v bool) { c.DetectApplicationWorksheetFunction = v }},
	"VBA262": {Get: func(c AnalyzeConfig) bool { return c.DetectHostBracketExpressions }, Set: func(c *AnalyzeConfig, v bool) { c.DetectHostBracketExpressions = v }},
	"VBA265": {Get: func(c AnalyzeConfig) bool { return c.DetectUnusedParameters }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnusedParameters = v }},
	"VBA266": {Get: func(c AnalyzeConfig) bool { return c.DetectUnusedPrivateConstants }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnusedPrivateConstants = v }},
	"VBA267": {Get: func(c AnalyzeConfig) bool { return c.DetectUnusedUDTMembers }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnusedUDTMembers = v }},
	"VBA268": {Get: func(c AnalyzeConfig) bool { return c.DetectNeverAssignedVariables }, Set: func(c *AnalyzeConfig, v bool) { c.DetectNeverAssignedVariables = v }},
	"VBA269": {Get: func(c AnalyzeConfig) bool { return c.DetectUnassignedVariableUsage }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUnassignedVariableUsage = v }},
	"VBA270": {Get: func(c AnalyzeConfig) bool { return c.DetectUdfCellReferenceNames }, Set: func(c *AnalyzeConfig, v bool) { c.DetectUdfCellReferenceNames = v }},
	"VBA271": {Get: func(c AnalyzeConfig) bool { return c.DetectOptionBaseParamArrayInconsistency }, Set: func(c *AnalyzeConfig, v bool) { c.DetectOptionBaseParamArrayInconsistency = v }},
	"VBA272": {Get: func(c AnalyzeConfig) bool { return c.DetectOptionBaseArrayInconsistency }, Set: func(c *AnalyzeConfig, v bool) { c.DetectOptionBaseArrayInconsistency = v }},
	"VBA273": {Get: func(c AnalyzeConfig) bool { return c.DetectImplicitByRefParameters }, Set: func(c *AnalyzeConfig, v bool) { c.DetectImplicitByRefParameters = v }},
	"VBA274": {Get: func(c AnalyzeConfig) bool { return c.DetectAssignedByValParameters }, Set: func(c *AnalyzeConfig, v bool) { c.DetectAssignedByValParameters = v }},
	"VBA275": {Get: func(c AnalyzeConfig) bool { return c.DetectByRefParametersCanBeByVal }, Set: func(c *AnalyzeConfig, v bool) { c.DetectByRefParametersCanBeByVal = v }},
	"VBA276": {Get: func(c AnalyzeConfig) bool { return c.DetectMisleadingPropertyValueByRef }, Set: func(c *AnalyzeConfig, v bool) { c.DetectMisleadingPropertyValueByRef = v }},
	"VBA277": {Get: func(c AnalyzeConfig) bool { return c.DetectRedundantByRefModifiers }, Set: func(c *AnalyzeConfig, v bool) { c.DetectRedundantByRefModifiers = v }},
	"VBA278": {Get: func(c AnalyzeConfig) bool { return c.DetectPublicMemberUnderscoreNames }, Set: func(c *AnalyzeConfig, v bool) { c.DetectPublicMemberUnderscoreNames = v }},
	"VBA279": {Get: func(c AnalyzeConfig) bool { return c.DetectDocumentModulePublicEnum }, Set: func(c *AnalyzeConfig, v bool) { c.DetectDocumentModulePublicEnum = v }},
	"VBA280": {Get: func(c AnalyzeConfig) bool { return c.DetectWriteOnlyProperty }, Set: func(c *AnalyzeConfig, v bool) { c.DetectWriteOnlyProperty = v }},
	"VBA281": {Get: func(c AnalyzeConfig) bool { return c.DetectPublicInterfaceEventMembers }, Set: func(c *AnalyzeConfig, v bool) { c.DetectPublicInterfaceEventMembers = v }},
	"VBA282": {Get: func(c AnalyzeConfig) bool { return c.DetectPredeclaredInstanceAccess }, Set: func(c *AnalyzeConfig, v bool) { c.DetectPredeclaredInstanceAccess = v }},
	"VBA283": {Get: func(c AnalyzeConfig) bool { return c.DetectInvalidIsMissingUsage }, Set: func(c *AnalyzeConfig, v bool) { c.DetectInvalidIsMissingUsage = v }},
}

var (
	configurableLintRules    = bindLintRules()
	configurableAnalyzeRules = bindAnalyzeRules()
	lintRuleByID             = indexLintRulesByID()
	analyzeRuleByID          = indexAnalyzeRulesByID()
)

func KnownDiagnosticID(id string) bool {
	_, ok := staticrules.Lookup(id)
	return ok
}

func LintDiagnosticID(id string) bool {
	rule, ok := staticrules.Lookup(id)
	return ok && rule.Family == staticrules.FamilyLint
}

func AnalyzeDiagnosticID(id string) bool {
	rule, ok := staticrules.Lookup(id)
	return ok && rule.Family == staticrules.FamilyAnalyze
}

func InlineSuppressibleDiagnosticID(id string) bool {
	rule, ok := staticrules.Lookup(id)
	return ok && rule.InlineSuppressible
}

func Default() Config {
	cfg := Config{
		Project: ProjectConfig{
			Name:  "sample",
			Entry: "Main.Run",
		},
		Excel: ExcelConfig{
			Path:          filepath.ToSlash(filepath.Join("build", "Book.xlsm")),
			Visible:       false,
			DisplayAlerts: false,
			Bridge:        "auto",
		},
		Src: SourceConfig{
			Modules:  filepath.ToSlash(filepath.Join("src", "modules")),
			Classes:  filepath.ToSlash(filepath.Join("src", "classes")),
			Forms:    filepath.ToSlash(filepath.Join("src", "forms")),
			Workbook: filepath.ToSlash(filepath.Join("src", "workbook")),
		},
		VBA: VBAConfig{
			Folders:                 true,
			FolderAnnotation:        "update",
			DefaultComponentFolders: true,
		},
		UserForm: UserFormConfig{
			CodeSource: "sidecar",
		},
		Pack: PackConfig{UserFormTopology: "template", Blank: BlankPackConfig{CodePage: 1252}},
		Backup: BackupConfig{
			Retention: BackupRetentionConfig{
				Enabled:        false,
				MaxCount:       20,
				MaxAgeDays:     30,
				MinKeep:        5,
				MaxTotalSizeMB: 2048,
			},
		},
		Fmt: FmtConfig{
			OperatorSpacing:    true,
			DeclarationSpacing: true,
			KeywordCasing:      true,
			BuiltinCasing:      true,
		},
	}
	for _, rule := range configurableLintRules {
		rule.Set(&cfg.Lint, rule.Default)
	}
	for _, rule := range configurableAnalyzeRules {
		rule.Set(&cfg.Analyze, rule.Default)
	}
	return cfg
}

// AnalyzeRuleEnabled reads a configurable analyzer rule through the config
// adapter boundary. The registry deliberately does not depend on Config.
func AnalyzeRuleEnabled(cfg AnalyzeConfig, id string) (bool, bool) {
	rule, ok := analyzeRuleByID[strings.ToUpper(strings.TrimSpace(id))]
	if !ok {
		return false, false
	}
	return rule.Get(cfg), true
}

// LintRuleEnabled reads a configurable lint rule through the config adapter
// boundary. The registry deliberately does not depend on Config.
func LintRuleEnabled(cfg LintConfig, id string) (bool, bool) {
	rule, ok := lintRuleByID[strings.ToUpper(strings.TrimSpace(id))]
	if !ok {
		return false, false
	}
	return rule.Get(cfg), true
}

// SetLintRuleEnabled writes a configurable lint rule through the config
// adapter boundary. It reports false for unknown or non-configurable IDs.
func SetLintRuleEnabled(cfg *LintConfig, id string, enabled bool) bool {
	rule, ok := lintRuleByID[strings.ToUpper(strings.TrimSpace(id))]
	if !ok {
		return false
	}
	rule.Set(cfg, enabled)
	return true
}

// SetAnalyzeRuleEnabled writes a configurable analyzer rule through the
// config adapter boundary. It reports false for unknown or non-configurable
// IDs.
func SetAnalyzeRuleEnabled(cfg *AnalyzeConfig, id string, enabled bool) bool {
	rule, ok := analyzeRuleByID[strings.ToUpper(strings.TrimSpace(id))]
	if !ok {
		return false
	}
	rule.Set(cfg, enabled)
	return true
}

func Load(cwd string) (Config, error) {
	return load(cwd, false)
}

func LoadAllowInvalidExcelBridge(cwd string) (Config, error) {
	return load(cwd, true)
}

func load(cwd string, allowInvalidExcelBridge bool) (Config, error) {
	cfg := Default()
	path := filepath.Join(cwd, FileName)
	if _, err := os.Stat(path); err != nil {
		if errors.Is(err, os.ErrNotExist) {
			return cfg, fmt.Errorf("%s not found: %w", FileName, ErrConfigNotFound)
		}
		return cfg, err
	}
	body, err := os.ReadFile(path)
	if err != nil {
		return cfg, err
	}
	meta, err := toml.Decode(string(body), &cfg)
	if err != nil {
		return cfg, err
	}
	// The public integer fields retain explicitly authored zero versions.
	// Decode presence from the same bytes so an omitted version cannot silently
	// select covered 0.x/x.0 metadata. LCID remains optional and defaults to 0.
	var presence struct {
		Semantic struct {
			References []struct {
				Major *int `toml:"major"`
				Minor *int `toml:"minor"`
			} `toml:"references"`
		} `toml:"semantic"`
	}
	if _, err := toml.Decode(string(body), &presence); err != nil {
		return cfg, err
	}
	for i, ref := range presence.Semantic.References {
		if ref.Major == nil || ref.Minor == nil {
			return cfg, fmt.Errorf("semantic.references[%d] requires major and minor", i)
		}
	}
	if meta.IsDefined("pack", "userform_topology") && strings.TrimSpace(cfg.Pack.UserFormTopology) == "" {
		return cfg, fmt.Errorf("pack.userform_topology must be one of template, source")
	}
	for _, key := range meta.Undecoded() {
		name := key.String()
		if name == "semantic" || strings.HasPrefix(name, "semantic.") {
			return cfg, fmt.Errorf("unknown semantic configuration key: %s", name)
		}
		if name == "pack" || strings.HasPrefix(name, "pack.") {
			return cfg, fmt.Errorf("unknown pack configuration key: %s", name)
		}
		if name == "metrics" || strings.HasPrefix(name, "metrics.") {
			return cfg, fmt.Errorf("unknown metrics configuration key: %s", name)
		}
		if name == "preflight" || strings.HasPrefix(name, "preflight.") {
			return cfg, fmt.Errorf("unknown preflight configuration key: %s", name)
		}
	}
	applyDefaults(&cfg)
	if err := applyLintRuleConfig(&cfg, meta); err != nil {
		return cfg, err
	}
	if err := applyAnalyzeRuleConfig(&cfg, meta); err != nil {
		return cfg, err
	}
	if err := normalizePreflightConfig(&cfg.Preflight); err != nil {
		return cfg, err
	}
	if err := normalizeExcelBridge(&cfg, allowInvalidExcelBridge); err != nil {
		return cfg, err
	}
	if err := normalizeMetricsExclude(&cfg.Metrics); err != nil {
		return cfg, err
	}
	if err := normalizeDevelopmentHTTPOrigins(&cfg.Analyze); err != nil {
		return cfg, err
	}
	return cfg, validate(cfg)
}

func normalizePreflightConfig(cfg *PreflightConfig) error {
	seen := make(map[string]struct{}, len(cfg.AllowedDiagnostics))
	normalized := make([]string, 0, len(cfg.AllowedDiagnostics))
	for _, raw := range cfg.AllowedDiagnostics {
		id := strings.ToUpper(strings.TrimSpace(raw))
		if id == "" {
			continue
		}
		rule, ok := staticrules.Lookup(id)
		if !ok {
			return fmt.Errorf("unknown diagnostic ID in [preflight].allowed_diagnostics: %s", id)
		}
		if !rule.PreflightBlocking {
			return fmt.Errorf("diagnostic ID is not preflight-blocking in [preflight].allowed_diagnostics: %s", id)
		}
		if _, ok := seen[id]; ok {
			continue
		}
		seen[id] = struct{}{}
		normalized = append(normalized, id)
	}
	cfg.AllowedDiagnostics = normalized
	return nil
}

func applyDefaults(cfg *Config) {
	defaults := Default()
	cfg.Lint.ProcedureNameConstant.ConstantName = strings.TrimSpace(cfg.Lint.ProcedureNameConstant.ConstantName)
	if cfg.Project.Name == "" {
		cfg.Project.Name = defaults.Project.Name
	}
	if cfg.Excel.Path == "" {
		cfg.Excel.Path = defaults.Excel.Path
	}
	if cfg.Excel.Bridge == "" {
		cfg.Excel.Bridge = defaults.Excel.Bridge
	}
	if cfg.Src.Modules == "" {
		cfg.Src.Modules = defaults.Src.Modules
	}
	if cfg.Src.Classes == "" {
		cfg.Src.Classes = defaults.Src.Classes
	}
	if cfg.Src.Forms == "" {
		cfg.Src.Forms = defaults.Src.Forms
	}
	if cfg.Src.Workbook == "" {
		cfg.Src.Workbook = defaults.Src.Workbook
	}
	if cfg.VBA.FolderAnnotation == "" {
		cfg.VBA.FolderAnnotation = defaults.VBA.FolderAnnotation
	}
	if cfg.UserForm.CodeSource == "" {
		cfg.UserForm.CodeSource = defaults.UserForm.CodeSource
	}
	if cfg.Pack.Blank.CodePage == 0 {
		cfg.Pack.Blank.CodePage = defaults.Pack.Blank.CodePage
	}
	if cfg.Pack.UserFormTopology == "" {
		cfg.Pack.UserFormTopology = defaults.Pack.UserFormTopology
	}
}

func validate(cfg Config) error {
	if err := validateSemanticReferences(cfg.Semantic); err != nil {
		return err
	}
	if err := conditional.ValidateConstants(cfg.VBA.ConditionalConstants); err != nil {
		return fmt.Errorf("vba.conditional_constants: %w", err)
	}
	if cfg.Lint.DetectRedundantStepOne && cfg.Lint.RequireExplicitStep {
		return errors.New("[lint].detect_redundant_step_one and [lint].require_explicit_step cannot both be enabled")
	}
	if cfg.Analyze.DetectImplicitByRefParameters && cfg.Analyze.DetectRedundantByRefModifiers {
		return errors.New("[analyze].detect_implicit_byref_parameters and [analyze].detect_redundant_byref_modifiers cannot both be enabled")
	}
	if cfg.Project.Entry == "" {
		return errors.New("project.entry is required")
	}
	if cfg.Excel.Path == "" {
		return errors.New("excel.path is required")
	}
	switch cfg.VBA.FolderAnnotation {
	case "update", "preserve", "ignore":
	default:
		return fmt.Errorf("vba.folder_annotation must be one of update, preserve, ignore")
	}
	switch cfg.UserForm.CodeSource {
	case "frm", "sidecar":
	default:
		return fmt.Errorf("userform.code_source must be one of frm, sidecar")
	}
	switch cfg.Pack.UserFormTopology {
	case "template", "source":
	default:
		return fmt.Errorf("pack.userform_topology must be one of template, source")
	}
	if cfg.Backup.Retention.MaxCount < 0 {
		return errors.New("backup.retention.max_count must be zero or greater")
	}
	if cfg.Backup.Retention.MaxAgeDays < 0 {
		return errors.New("backup.retention.max_age_days must be zero or greater")
	}
	if cfg.Backup.Retention.MinKeep < 0 {
		return errors.New("backup.retention.min_keep must be zero or greater")
	}
	if cfg.Backup.Retention.MaxTotalSizeMB < 0 {
		return errors.New("backup.retention.max_total_size_mb must be zero or greater")
	}
	if cfg.Backup.Retention.MaxCount > 0 && cfg.Backup.Retention.MinKeep > cfg.Backup.Retention.MaxCount {
		return errors.New("backup.retention.min_keep must be less than or equal to backup.retention.max_count when max_count is enabled")
	}
	if err := validateMetricsThresholds(cfg.Metrics.Thresholds); err != nil {
		return err
	}
	if err := validateMetricsHotspots(cfg.Metrics.Hotspots); err != nil {
		return err
	}
	if cfg.Lint.ProcedureNameConstant.Enabled {
		name := strings.TrimSpace(cfg.Lint.ProcedureNameConstant.ConstantName)
		if name == "" {
			return errors.New("lint.procedure_name_constant.constant_name is required when enabled")
		}
		if !validVBAIdentifier(name) {
			return fmt.Errorf("lint.procedure_name_constant.constant_name must be a VBA identifier: %q", name)
		}
	}
	return nil
}

func validateMetricsHotspots(hotspots HotspotsConfig) error {
	if hotspots.ProcedureTopN < 0 {
		return errors.New("metrics.hotspots.procedure_top_n must be zero or greater")
	}
	if hotspots.ModuleTopN < 0 {
		return errors.New("metrics.hotspots.module_top_n must be zero or greater")
	}
	for _, item := range []struct {
		name  string
		value float64
	}{
		{"procedure_score_threshold", hotspots.ProcedureScoreThreshold},
		{"module_score_threshold", hotspots.ModuleScoreThreshold},
	} {
		// A zero threshold disables filtering; otherwise scores are percentages.
		if math.IsNaN(item.value) || item.value < 0 || item.value > 100 {
			return fmt.Errorf("metrics.hotspots.%s must be zero or between 1 and 100", item.name)
		}
		if item.value != 0 && item.value < 1 {
			return fmt.Errorf("metrics.hotspots.%s must be zero or between 1 and 100", item.name)
		}
	}
	return nil
}

func validateMetricsThresholds(thresholds Thresholds) error {
	values := []struct {
		name  string
		value int
	}{
		{"cyclomatic_complexity", thresholds.CyclomaticComplexity},
		{"max_nesting_depth", thresholds.MaxNestingDepth},
		{"statement_count", thresholds.StatementCount},
		{"source_line_count", thresholds.SourceLineCount},
		{"branch_count", thresholds.BranchCount},
		{"loop_count", thresholds.LoopCount},
		{"goto_count", thresholds.GoToCount},
		{"exit_point_count", thresholds.ExitPointCount},
		{"parameter_count", thresholds.ParameterCount},
		{"byref_parameter_count", thresholds.ByRefParameterCount},
		{"local_variable_count", thresholds.LocalVariableCount},
		{"call_fan_out", thresholds.CallFanOut},
	}
	for _, item := range values {
		if item.value < 0 {
			return fmt.Errorf("metrics.thresholds.%s must be zero or greater", item.name)
		}
	}
	return nil
}

// normalizeMetricsExclude validates and canonicalizes procedure-metrics file
// globs. Unlike build.exclude, metrics excludes are normalized as part of
// configuration loading because the metrics collector consumes them directly.
func normalizeMetricsExclude(cfg *MetricsConfig) error {
	seen := map[string]bool{}
	patterns := make([]string, 0, len(cfg.Exclude))
	for _, value := range cfg.Exclude {
		pattern := filepath.ToSlash(strings.TrimSpace(strings.ReplaceAll(value, "\\", "/")))
		if pattern == "" {
			return errors.New("metrics.exclude must not contain an empty pattern")
		}
		if strings.HasPrefix(pattern, "/") || isDriveAbsolute(pattern) || pattern == ".." || strings.HasPrefix(pattern, "../") || strings.Contains(pattern, "/../") {
			return fmt.Errorf("metrics exclusion pattern %q must be project-root-relative", value)
		}
		if !doublestar.ValidatePattern(pattern) {
			return fmt.Errorf("invalid metrics exclusion pattern %q", value)
		}
		if !seen[pattern] {
			seen[pattern] = true
			patterns = append(patterns, pattern)
		}
	}
	sort.Strings(patterns)
	cfg.Exclude = patterns
	return nil
}

func normalizeDevelopmentHTTPOrigins(cfg *AnalyzeConfig) error {
	seen := make(map[string]bool, len(cfg.DevelopmentHTTPOrigins))
	origins := make([]string, 0, len(cfg.DevelopmentHTTPOrigins))
	for _, value := range cfg.DevelopmentHTTPOrigins {
		origin, err := NormalizeDevelopmentHTTPOrigin(value)
		if err != nil {
			return fmt.Errorf("invalid analyze.development_http_origins entry %q: %w", value, err)
		}
		if !seen[origin] {
			seen[origin] = true
			origins = append(origins, origin)
		}
	}
	sort.Strings(origins)
	cfg.DevelopmentHTTPOrigins = origins
	return nil
}

// NormalizeDevelopmentHTTPOrigin validates and canonicalizes an explicitly
// trusted development HTTP origin. It intentionally accepts origins only: URL
// credentials, paths, queries, fragments, wildcards, and HTTPS are rejected.
func NormalizeDevelopmentHTTPOrigin(value string) (string, error) {
	raw := strings.TrimSpace(value)
	if raw == "" || raw != value {
		return "", errors.New("must be a non-empty absolute HTTP origin without surrounding whitespace")
	}
	if strings.Contains(raw, "*") {
		return "", errors.New("wildcards are not allowed")
	}
	if strings.Contains(raw, "#") {
		return "", errors.New("fragments are not allowed")
	}
	parsed, err := url.Parse(raw)
	if err != nil {
		return "", fmt.Errorf("must be a valid absolute HTTP origin: %w", err)
	}
	if !strings.EqualFold(parsed.Scheme, "http") || parsed.Host == "" || parsed.Opaque != "" {
		return "", errors.New("must use http:// with an absolute host")
	}
	if parsed.User != nil {
		return "", errors.New("userinfo is not allowed")
	}
	if parsed.Path != "" || parsed.RawPath != "" || parsed.RawQuery != "" || parsed.ForceQuery || parsed.Fragment != "" {
		return "", errors.New("paths, queries, and fragments are not allowed")
	}
	host := parsed.Hostname()
	if host == "" {
		return "", errors.New("host is required")
	}
	port := parsed.Port()
	if port != "" {
		portNumber, err := strconv.Atoi(port)
		if err != nil || portNumber < 1 || portNumber > 65535 {
			return "", errors.New("port must be between 1 and 65535")
		}
		if portNumber == 80 {
			port = ""
		} else {
			port = strconv.Itoa(portNumber)
		}
	}
	if ip := net.ParseIP(host); ip != nil {
		host = ip.String()
	} else {
		host = strings.ToLower(host)
	}
	if port != "" {
		host = net.JoinHostPort(host, port)
	} else if strings.Contains(host, ":") {
		host = "[" + host + "]"
	}
	return "http://" + host, nil
}

func isDriveAbsolute(path string) bool {
	return len(path) >= 2 && path[1] == ':' && ((path[0] >= 'a' && path[0] <= 'z') || (path[0] >= 'A' && path[0] <= 'Z'))
}

func validVBAIdentifier(name string) bool {
	runes := []rune(name)
	if len(runes) == 0 || len(runes) > 255 || !unicode.IsLetter(runes[0]) {
		return false
	}
	for _, r := range runes[1:] {
		if r != '_' && !unicode.IsLetter(r) && !unicode.IsDigit(r) {
			return false
		}
	}
	return true
}

func indexLintRulesByID() map[string]lintRuleConfig {
	out := make(map[string]lintRuleConfig, len(configurableLintRules))
	for _, rule := range configurableLintRules {
		out[rule.ID] = rule
	}
	return out
}

func bindLintRules() []lintRuleConfig {
	metadata := staticrules.ByFamily(staticrules.FamilyLint)
	out := make([]lintRuleConfig, 0, len(lintRuleAdapters))
	for _, rule := range metadata {
		if !rule.Configurable {
			continue
		}
		adapter, ok := lintRuleAdapters[rule.ID]
		if !ok {
			panic(fmt.Sprintf("missing lint config adapter for %s", rule.ID))
		}
		out = append(out, lintRuleConfig{
			ID: rule.ID, Key: rule.ConfigurationKey, Default: rule.DefaultEnabled, lintRuleAdapter: adapter,
		})
	}
	if len(out) != len(lintRuleAdapters) {
		panic("lint config adapters do not match configurable rule metadata")
	}
	return out
}

func bindAnalyzeRules() []analyzeRuleConfig {
	metadata := staticrules.ByFamily(staticrules.FamilyAnalyze)
	out := make([]analyzeRuleConfig, 0, len(analyzeRuleAdapters))
	for _, rule := range metadata {
		if !rule.Configurable {
			continue
		}
		adapter, ok := analyzeRuleAdapters[rule.ID]
		if !ok {
			panic(fmt.Sprintf("missing analyze config adapter for %s", rule.ID))
		}
		out = append(out, analyzeRuleConfig{
			ID: rule.ID, Key: rule.ConfigurationKey, Default: rule.DefaultEnabled, analyzeRuleAdapter: adapter,
		})
	}
	if len(out) != len(analyzeRuleAdapters) {
		panic("analyze config adapters do not match configurable rule metadata")
	}
	return out
}

func indexAnalyzeRulesByID() map[string]analyzeRuleConfig {
	out := make(map[string]analyzeRuleConfig, len(configurableAnalyzeRules))
	for _, rule := range configurableAnalyzeRules {
		out[rule.ID] = rule
	}
	return out
}

func applyLintRuleConfig(cfg *Config, meta toml.MetaData) error {
	disabled, disabledSet, err := normalizeDisabledLintRules(cfg.Lint.DisabledRules)
	if err != nil {
		return err
	}
	cfg.Lint.DisabledRules = disabled
	warnings := make([]map[string]any, 0)
	for _, rule := range configurableLintRules {
		if rule.ID == "VB044" {
			continue
		}
		if !meta.IsDefined("lint", rule.Key) {
			continue
		}
		warnings = append(warnings, map[string]any{
			"code":    "deprecated_lint_rule_config",
			"message": deprecatedRuleConfigMessage("lint", rule.Key, rule.ID, rule.Get(cfg.Lint), rule.Default),
			"rule":    rule.ID,
			"key":     rule.Key,
		})
		if rule.Get(cfg.Lint) && disabledSet[rule.ID] {
			warnings = append(warnings,
				map[string]any{
					"code":    "conflicting_lint_rule_config",
					"message": fmt.Sprintf("lint rule %s is enabled by [lint].%s=true but also listed in [lint].disabled_rules.", rule.ID, rule.Key),
					"rule":    rule.ID,
					"key":     rule.Key,
				},
				map[string]any{
					"code":    "disabled_rules_precedence",
					"message": "[lint].disabled_rules takes precedence.",
					"rule":    rule.ID,
					"key":     rule.Key,
				},
			)
		}
	}
	if cfg.Lint.ProcedureNameConstant.Enabled && disabledSet["VB044"] {
		warnings = append(warnings,
			map[string]any{
				"code":    "conflicting_lint_rule_config",
				"message": "lint rule VB044 is enabled by [lint.procedure_name_constant] but also listed in [lint].disabled_rules.",
				"rule":    "VB044",
				"key":     "procedure_name_constant",
			},
			map[string]any{
				"code":    "disabled_rules_precedence",
				"message": "[lint].disabled_rules takes precedence.",
				"rule":    "VB044",
				"key":     "procedure_name_constant",
			},
		)
	}
	for id := range disabledSet {
		rule := lintRuleByID[id]
		rule.Set(&cfg.Lint, false)
	}
	cfg.Warnings = append(cfg.Warnings, warnings...)
	return nil
}

func normalizeDisabledLintRules(ids []string) ([]string, map[string]bool, error) {
	seen := map[string]bool{}
	out := make([]string, 0, len(ids))
	for _, raw := range ids {
		id := strings.ToUpper(strings.TrimSpace(raw))
		if id == "" {
			continue
		}
		if _, ok := lintRuleByID[id]; !ok {
			if rule, known := staticrules.Lookup(id); known && rule.Family == staticrules.FamilyLint && !rule.Configurable {
				return nil, nil, fmt.Errorf("lint rule ID is not configurable in [lint].disabled_rules: %s", id)
			}
			return nil, nil, fmt.Errorf("unknown lint rule ID in [lint].disabled_rules: %s", id)
		}
		if seen[id] {
			continue
		}
		seen[id] = true
		out = append(out, id)
	}
	return out, seen, nil
}

func applyAnalyzeRuleConfig(cfg *Config, meta toml.MetaData) error {
	disabled, disabledSet, err := normalizeDisabledAnalyzeRules(cfg.Analyze.DisabledRules)
	if err != nil {
		return err
	}
	cfg.Analyze.DisabledRules = disabled
	warnings := make([]map[string]any, 0)
	for _, rule := range configurableAnalyzeRules {
		if !meta.IsDefined("analyze", rule.Key) {
			continue
		}
		warnings = append(warnings, map[string]any{
			"code":    "deprecated_analyze_rule_config",
			"message": deprecatedRuleConfigMessage("analyze", rule.Key, rule.ID, rule.Get(cfg.Analyze), rule.Default),
			"rule":    rule.ID,
			"key":     rule.Key,
		})
		if rule.Get(cfg.Analyze) && disabledSet[rule.ID] {
			warnings = append(warnings,
				map[string]any{
					"code":    "conflicting_analyze_rule_config",
					"message": fmt.Sprintf("analyze rule %s is enabled by [analyze].%s=true but also listed in [analyze].disabled_rules.", rule.ID, rule.Key),
					"rule":    rule.ID,
					"key":     rule.Key,
				},
				map[string]any{
					"code":    "analyze_disabled_rules_precedence",
					"message": "[analyze].disabled_rules takes precedence.",
					"rule":    rule.ID,
					"key":     rule.Key,
				},
			)
		}
	}
	for id := range disabledSet {
		rule := analyzeRuleByID[id]
		rule.Set(&cfg.Analyze, false)
	}
	cfg.Warnings = append(cfg.Warnings, warnings...)
	return nil
}

func deprecatedRuleConfigMessage(section, key, id string, enabled, defaultEnabled bool) string {
	qualifiedKey := fmt.Sprintf("[%s].%s", section, key)
	switch {
	case !enabled:
		if defaultEnabled {
			return fmt.Sprintf("%s=false is deprecated. Use [%s].disabled_rules = [%q] instead.", qualifiedKey, section, id)
		}
		return fmt.Sprintf("%s=false is deprecated and redundant because %s is disabled by default. Remove %s.", qualifiedKey, id, qualifiedKey)
	case defaultEnabled:
		return fmt.Sprintf("%s=true is deprecated and redundant because %s is enabled by default. Remove %s.", qualifiedKey, id, qualifiedKey)
	default:
		return fmt.Sprintf("%s=true is deprecated but remains the compatibility opt-in for %s; keep it until an opt-in replacement is available.", qualifiedKey, id)
	}
}

func normalizeDisabledAnalyzeRules(ids []string) ([]string, map[string]bool, error) {
	seen := map[string]bool{}
	out := make([]string, 0, len(ids))
	for _, raw := range ids {
		id := strings.ToUpper(strings.TrimSpace(raw))
		if id == "" {
			continue
		}
		if _, ok := analyzeRuleByID[id]; !ok {
			if rule, known := staticrules.Lookup(id); known && rule.Family == staticrules.FamilyAnalyze && !rule.Configurable {
				return nil, nil, fmt.Errorf("analyze rule ID is not configurable in [analyze].disabled_rules: %s", id)
			}
			return nil, nil, fmt.Errorf("unknown analyze rule ID in [analyze].disabled_rules: %s", id)
		}
		if seen[id] {
			continue
		}
		seen[id] = true
		out = append(out, id)
	}
	return out, seen, nil
}

func normalizeExcelBridge(cfg *Config, allowInvalid bool) error {
	mode, err := excelbridge.ParseMode(cfg.Excel.Bridge)
	if err != nil {
		if allowInvalid {
			return nil
		}
		if errors.Is(err, excelbridge.ErrInvalidMode) {
			return ErrInvalidExcelBridge
		}
		return err
	}
	cfg.Excel.Bridge = string(mode)
	return nil
}

func renderPreflightConfig(cfg PreflightConfig) string {
	var b strings.Builder
	b.WriteString("# Diagnostics remain enabled and visible when allowed here; only their\n")
	b.WriteString("# source-preflight blocking effect is waived. Excel/VBE compilation may still fail.\n")
	if len(cfg.AllowedDiagnostics) == 0 {
		b.WriteString("allowed_diagnostics = []\n")
		return b.String()
	}
	b.WriteString("allowed_diagnostics = [\n")
	for _, id := range cfg.AllowedDiagnostics {
		b.WriteString("  \"")
		b.WriteString(id)
		b.WriteString("\",\n")
	}
	b.WriteString("]\n")
	return b.String()
}

func renderLintConfig(cfg LintConfig) string {
	var b strings.Builder
	b.WriteString("# Disable specific lint rules by diagnostic ID.\n")
	b.WriteString("#\n")
	b.WriteString("# Example:\n")
	b.WriteString("# disabled_rules = [\n")
	b.WriteString("#   \"VB006\", # Allow public module-level fields in this legacy project.\n")
	b.WriteString("# ]\n")
	disabled := disabledLintRuleIDsForWrite(cfg)
	if len(disabled) == 0 {
		b.WriteString("disabled_rules = []\n")
	} else {
		b.WriteString("disabled_rules = [\n")
		for _, id := range disabled {
			b.WriteString("  \"")
			b.WriteString(id)
			b.WriteString("\",\n")
		}
		b.WriteString("]\n")
	}
	optIn := legacyOptInLintRulesForWrite(cfg)
	optInSet := map[string]bool{}
	for _, rule := range optIn {
		optInSet[rule.Key] = true
	}
	b.WriteString("\n")
	b.WriteString("# VB020 unused-local-variable warnings are enabled by default.\n")
	b.WriteString("# Add \"VB020\" to disabled_rules if a project intentionally keeps scratch locals.\n")
	b.WriteString("#\n")
	b.WriteString("# Optional project-wide lint rules. They are disabled by default because\n")
	b.WriteString("# they can be noisy in projects with callback-heavy or workbook-driven VBA.\n")
	b.WriteString("# Uncomment individual rules to enable them.\n")
	for _, rule := range configurableLintRules {
		if rule.ID == "VB044" || rule.Default || optInSet[rule.Key] {
			continue
		}
		b.WriteString("# ")
		b.WriteString(rule.Key)
		b.WriteString(" = true # ")
		b.WriteString(rule.ID)
		b.WriteString("\n")
	}
	b.WriteString("\n# Note: VB084 (detect_redundant_step_one) and VB085 (require_explicit_step)\n")
	b.WriteString("# express opposite policies for For Step clauses; enable at most one.\n")
	if len(optIn) > 0 {
		b.WriteString("\n")
		b.WriteString("# Enabled optional lint settings.\n")
		for _, rule := range optIn {
			b.WriteString(rule.Key)
			b.WriteString(" = true\n")
		}
	}
	if cfg.ProcedureNameConstant.Enabled {
		b.WriteString("\n[lint.procedure_name_constant]\n")
		b.WriteString("enabled = true\n")
		b.WriteString("constant_name = ")
		b.WriteString(strconv.Quote(cfg.ProcedureNameConstant.ConstantName))
		b.WriteString("\n")
	} else {
		b.WriteString("\n# Optional local procedure-name constant check (VB044).\n")
		b.WriteString("# [lint.procedure_name_constant]\n")
		b.WriteString("# enabled = true\n")
		b.WriteString("# constant_name = \"PROCEDURE_NAME\"\n")
	}
	return b.String()
}

func disabledLintRuleIDsForWrite(cfg LintConfig) []string {
	seen := map[string]bool{}
	for _, raw := range cfg.DisabledRules {
		id := strings.ToUpper(strings.TrimSpace(raw))
		if _, ok := lintRuleByID[id]; ok {
			seen[id] = true
		}
	}
	for _, rule := range configurableLintRules {
		if rule.Default && !rule.Get(cfg) {
			seen[rule.ID] = true
		}
	}
	out := make([]string, 0, len(seen))
	for _, rule := range configurableLintRules {
		if seen[rule.ID] {
			out = append(out, rule.ID)
		}
	}
	return out
}

func legacyOptInLintRulesForWrite(cfg LintConfig) []lintRuleConfig {
	var out []lintRuleConfig
	for _, rule := range configurableLintRules {
		if rule.ID == "VB044" {
			continue
		}
		if !rule.Default && rule.Get(cfg) {
			out = append(out, rule)
		}
	}
	return out
}

func renderAnalyzeConfig(cfg AnalyzeConfig) string {
	var b strings.Builder
	b.WriteString("# Disable specific analyzer rules by diagnostic ID.\n")
	b.WriteString("#\n")
	b.WriteString("# Example:\n")
	b.WriteString("# disabled_rules = [\n")
	b.WriteString("#   \"VBA205\", # Allow active worksheet dependencies in this legacy project.\n")
	b.WriteString("# ]\n")
	disabled := disabledAnalyzeRuleIDsForWrite(cfg)
	if len(disabled) == 0 {
		b.WriteString("disabled_rules = []\n")
	} else {
		b.WriteString("disabled_rules = [\n")
		for _, id := range disabled {
			b.WriteString("  \"")
			b.WriteString(id)
			b.WriteString("\",\n")
		}
		b.WriteString("]\n")
	}
	b.WriteString("\n# Plain HTTP origins explicitly allowed for development use.\n")
	b.WriteString("development_http_origins = [")
	for i, origin := range cfg.DevelopmentHTTPOrigins {
		if i > 0 {
			b.WriteString(", ")
		}
		b.WriteString(strconv.Quote(origin))
	}
	b.WriteString("]\n")
	optIn := legacyOptInAnalyzeRulesForWrite(cfg)
	optInSet := map[string]bool{}
	for _, rule := range optIn {
		optInSet[rule.Key] = true
	}
	b.WriteString("\n")
	if !optInSet["detect_function_return_path"] {
		b.WriteString("# Optional dataflow-sensitive analyzer rules are disabled by default.\n")
		b.WriteString("# Uncomment the following setting to check Function and Property Get return paths.\n")
		b.WriteString("# detect_function_return_path = true # VBA210\n")
	}
	b.WriteString("\n# Other optional analyzer rules (commented suggestions; also see the diagnostic catalog):\n")
	for _, rule := range configurableAnalyzeRules {
		if rule.Default || rule.Key == "detect_function_return_path" || optInSet[rule.Key] {
			continue
		}
		b.WriteString("# ")
		b.WriteString(rule.Key)
		b.WriteString(" = true # ")
		b.WriteString(rule.ID)
		b.WriteString("\n")
	}
	b.WriteString("# Note: detect_implicit_byref_parameters (VBA273) and\n")
	b.WriteString("# detect_redundant_byref_modifiers (VBA277) express opposite ByRef style\n")
	b.WriteString("# policies; enabling both fails configuration validation.\n")
	if len(optIn) > 0 {
		b.WriteString("\n# Enabled optional analyzer settings.\n")
		for _, rule := range optIn {
			b.WriteString(rule.Key)
			b.WriteString(" = true\n")
		}
	}
	return b.String()
}

func disabledAnalyzeRuleIDsForWrite(cfg AnalyzeConfig) []string {
	seen := map[string]bool{}
	for _, raw := range cfg.DisabledRules {
		id := strings.ToUpper(strings.TrimSpace(raw))
		if _, ok := analyzeRuleByID[id]; ok {
			seen[id] = true
		}
	}
	for _, rule := range configurableAnalyzeRules {
		if rule.Default && !rule.Get(cfg) {
			seen[rule.ID] = true
		}
	}
	out := make([]string, 0, len(seen))
	for _, rule := range configurableAnalyzeRules {
		if seen[rule.ID] {
			out = append(out, rule.ID)
		}
	}
	return out
}

func legacyOptInAnalyzeRulesForWrite(cfg AnalyzeConfig) []analyzeRuleConfig {
	var out []analyzeRuleConfig
	for _, rule := range configurableAnalyzeRules {
		if !rule.Default && rule.Get(cfg) {
			out = append(out, rule)
		}
	}
	return out
}

func renderBuildConfig(cfg BuildConfig) string {
	var b strings.Builder
	b.WriteString("# Release build source filtering. This affects `build` only; `push` and `pack`\n")
	b.WriteString("# always use the complete source tree.\n")
	b.WriteString("[build]\n")
	b.WriteString("# Project-root-relative doublestar globs excluded from `xlflow build`.\n")
	if len(cfg.Exclude) == 0 {
		b.WriteString("exclude = []\n")
		return b.String()
	}
	b.WriteString("exclude = [\n")
	for _, pattern := range cfg.Exclude {
		b.WriteString("  ")
		b.WriteString(strconv.Quote(pattern))
		b.WriteString(",\n")
	}
	b.WriteString("]\n")
	return b.String()
}

func renderPackConfig(cfg PackConfig) string {
	return fmt.Sprintf("# UserForm topology authority for template-backed `xlflow pack`.\n"+
		"# Valid values: \"template\", \"source\". Blank mode is always source-authoritative.\n"+
		"[pack]\nuserform_topology = %q\n\n"+
		"# VBA project code page when generating a blank workbook (`xlflow pack --blank`).\n"+
		"# Linux/macOS `new --code-page` selects the initial workbook's code page.\n"+
		"# Changing this later does not change a saved workbook's encoding.\n"+
		"# `push --backend file` uses the code page embedded in the existing workbook.\n"+
		"# For a different code page, use `pack --blank` to generate a separate fresh artifact.\n"+
		"# Blank generation requires only ThisWorkbook and Sheet1 document modules;\n"+
		"# it does not convert or replace an arbitrary existing workbook.\n"+
		"[pack.blank]\ncode_page = %d\n", cfg.UserFormTopology, cfg.Blank.CodePage)
}

func renderMetricsConfig(cfg MetricsConfig) string {
	var b strings.Builder
	b.WriteString("# Procedure complexity metrics.\n")
	b.WriteString("[metrics]\n")
	b.WriteString("# Project-root-relative doublestar globs excluded from metric collection.\n")
	b.WriteString("exclude = [")
	for i, pattern := range cfg.Exclude {
		if i > 0 {
			b.WriteString(", ")
		}
		b.WriteString(strconv.Quote(pattern))
	}
	b.WriteString("]\n\n")
	b.WriteString("# A value of zero disables that threshold; positive values are strict upper bounds.\n")
	b.WriteString("[metrics.thresholds]\n")
	for _, item := range []struct {
		name  string
		value int
	}{
		{"cyclomatic_complexity", cfg.Thresholds.CyclomaticComplexity},
		{"max_nesting_depth", cfg.Thresholds.MaxNestingDepth},
		{"statement_count", cfg.Thresholds.StatementCount},
		{"source_line_count", cfg.Thresholds.SourceLineCount},
		{"branch_count", cfg.Thresholds.BranchCount},
		{"loop_count", cfg.Thresholds.LoopCount},
		{"goto_count", cfg.Thresholds.GoToCount},
		{"exit_point_count", cfg.Thresholds.ExitPointCount},
		{"parameter_count", cfg.Thresholds.ParameterCount},
		{"byref_parameter_count", cfg.Thresholds.ByRefParameterCount},
		{"local_variable_count", cfg.Thresholds.LocalVariableCount},
		{"call_fan_out", cfg.Thresholds.CallFanOut},
	} {
		fmt.Fprintf(&b, "%s = %d\n", item.name, item.value)
	}
	b.WriteString("\n# Optional hotspot ranking. A zero top-N or score threshold disables it.\n")
	b.WriteString("[metrics.hotspots]\n")
	fmt.Fprintf(&b, "procedure_top_n = %d\n", cfg.Hotspots.ProcedureTopN)
	fmt.Fprintf(&b, "module_top_n = %d\n", cfg.Hotspots.ModuleTopN)
	fmt.Fprintf(&b, "procedure_score_threshold = %g\n", cfg.Hotspots.ProcedureScoreThreshold)
	fmt.Fprintf(&b, "module_score_threshold = %g\n", cfg.Hotspots.ModuleScoreThreshold)
	return b.String()
}

func Write(path string, cfg Config) (err error) {
	if err := validateSemanticReferences(cfg.Semantic); err != nil {
		return err
	}
	if err := conditional.ValidateConstants(cfg.VBA.ConditionalConstants); err != nil {
		return fmt.Errorf("vba.conditional_constants: %w", err)
	}
	preflightConfig := cfg.Preflight
	if err := normalizePreflightConfig(&preflightConfig); err != nil {
		return err
	}
	metricsConfig := cfg.Metrics
	if err := normalizeMetricsExclude(&metricsConfig); err != nil {
		return err
	}
	if err := validateMetricsThresholds(metricsConfig.Thresholds); err != nil {
		return err
	}
	if err := validateMetricsHotspots(metricsConfig.Hotspots); err != nil {
		return err
	}
	analyzeConfig := cfg.Analyze
	if err := normalizeDevelopmentHTTPOrigins(&analyzeConfig); err != nil {
		return err
	}
	f, err := os.OpenFile(path, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o644)
	if err != nil {
		return err
	}
	defer func() {
		if closeErr := f.Close(); err == nil && closeErr != nil {
			err = closeErr
		}
	}()

	lintConfigText := renderLintConfig(cfg.Lint)
	analyzeConfigText := renderAnalyzeConfig(analyzeConfig)
	buildConfigText := renderBuildConfig(cfg.Build)
	packConfigText := renderPackConfig(cfg.Pack)
	metricsConfigText := renderMetricsConfig(metricsConfig)
	preflightConfigText := renderPreflightConfig(preflightConfig)
	conditionalConstantsText := renderConditionalConstants(cfg.VBA.ConditionalConstants)

	const tmpl = `# Project identity and entry point.
[project]
# Project name used in output messages. Falls back to the workbook base name.
name = %q
# Default macro invoked by xlflow run when no positional macro is given.
entry = %q

# Excel automation settings.
[excel]
# Path to the workbook, relative to the project root or absolute.
path = %q
# Make the Excel application window visible during automation.
visible = %t
# Suppress Excel alert dialogs (e.g. overwrite confirmations).
display_alerts = %t
# Excel bridge mode. Valid values: "auto", "dotnet".
bridge = %q

# Source tree directories.
[src]
# Directory for standard .bas modules.
modules = %q
# Directory for class .cls modules.
classes = %q
# Directory for UserForm .frm files.
forms = %q
# Directory for workbook document module text.
workbook = %q

# VBE component folder support (Rubberduck-style).
[vba]
# Enable @Folder("A.B") annotations and nested source paths.
folders = %t
# How xlflow handles @Folder annotations during push.
# Valid values: "update", "preserve", "ignore".
#   "update"    – rewrite from source directory layout.
#   "preserve"  – keep existing annotations as-is.
#   "ignore"    – disable folder annotation read/write.
folder_annotation = %q
# Automatically assign default folder annotations based on source paths.
default_component_folders = %t

# Project conditional-compilation constants. Values are VBA literal expressions.
# Specify platform constants explicitly when the workbook target is known.
%s

# Optional Erl instrumentation. When enabled, push numbers only temporary
# import copies; tracked source remains unnumbered.
# [vba.line_numbers]
# enabled = true

# UserForm source mode.
[userform]
# Where UserForm code-behind lives in the source tree.
# Valid values: "frm", "sidecar".
#   "frm"     – code is kept inside the exported .frm file.
#   "sidecar" – code is split into src/forms/code/<FormName>.bas.
code_source = %q

%s
%s
%s
# Automatic backup retention is disabled by default. Uncomment to prune old
# metadata-backed backups for the configured workbook after successful backup-
# producing push and rollback operations.
# [backup.retention]
# enabled = false
# max_count = 20
# max_age_days = 30
# min_keep = 5
# max_total_size_mb = 2048

# VBA formatter settings.
[fmt]
# Normalize spacing around safe binary operators in xlflow fmt.
operator_spacing = %t
# Normalize spacing in safe VBA declarations in xlflow fmt.
declaration_spacing = %t
# Normalize VBA keyword casing in xlflow fmt.
keyword_casing = %t
# Normalize known VBA/Excel/Office built-in identifier casing in xlflow fmt.
builtin_casing = %t

# Source-preflight diagnostic waivers.
[preflight]
%s

# Static analysis rules.
[lint]
%s

# Runtime-risk analysis rules.
[analyze]
%s
`
	_, err = fmt.Fprintf(f, tmpl,
		cfg.Project.Name, cfg.Project.Entry,
		cfg.Excel.Path, cfg.Excel.Visible, cfg.Excel.DisplayAlerts, cfg.Excel.Bridge,
		cfg.Src.Modules, cfg.Src.Classes, cfg.Src.Forms, cfg.Src.Workbook,
		cfg.VBA.Folders, cfg.VBA.FolderAnnotation, cfg.VBA.DefaultComponentFolders,
		conditionalConstantsText,
		cfg.UserForm.CodeSource,
		buildConfigText,
		packConfigText,
		metricsConfigText,
		cfg.Fmt.OperatorSpacing, cfg.Fmt.DeclarationSpacing, cfg.Fmt.KeywordCasing, cfg.Fmt.BuiltinCasing,
		preflightConfigText,
		lintConfigText,
		analyzeConfigText,
	)
	if err == nil && (cfg.Semantic.ReferencesComplete || len(cfg.Semantic.References) > 0) {
		_, err = fmt.Fprint(f, "\n"+renderSemanticConfig(cfg.Semantic))
	}
	return err
}

func renderConditionalConstants(constants map[string]string) string {
	if len(constants) == 0 {
		return "# conditional_constants = {}"
	}
	names := make([]string, 0, len(constants))
	for name := range constants {
		names = append(names, name)
	}
	sort.Strings(names)
	entries := make([]string, 0, len(names))
	for _, name := range names {
		entries = append(entries, strconv.Quote(name)+" = "+strconv.Quote(constants[name]))
	}
	return "conditional_constants = { " + strings.Join(entries, ", ") + " }"
}

func UpdateUserFormCodeSource(path string, codeSource string) error {
	codeSource = strings.TrimSpace(codeSource)
	switch codeSource {
	case "frm", "sidecar":
	default:
		return fmt.Errorf("userform.code_source must be one of frm, sidecar")
	}
	return updateConfigScalar(path, "userform", "code_source", strconv.Quote(codeSource))
}

// UpdateBlankCodePage seeds blank generation from a scaffold's VBA project
// without rewriting unrelated configuration or comments.
func UpdateBlankCodePage(path string, codePage uint16) error {
	if codePage == 0 {
		return fmt.Errorf("pack.blank.code_page must be nonzero")
	}
	return updateConfigScalar(path, "pack.blank", "code_page", strconv.Itoa(int(codePage)))
}

func updateConfigScalar(path, sectionName, key, value string) error {
	body, err := os.ReadFile(path)
	if err != nil {
		return err
	}
	return os.WriteFile(path, renderConfigScalar(body, sectionName, key, value), 0o644)
}

// WithSidecarCodeSource renders only the migration scalar, without file I/O.
func WithSidecarCodeSource(body []byte) []byte {
	return renderConfigScalar(body, "userform", "code_source", strconv.Quote("sidecar"))
}

func renderConfigScalar(body []byte, sectionName, key, value string) []byte {
	text := string(body)
	newline := "\n"
	if strings.Contains(text, "\r\n") {
		newline = "\r\n"
	}
	hadTrailingNewline := strings.HasSuffix(text, "\n") || strings.HasSuffix(text, "\r")
	normalized := strings.ReplaceAll(strings.ReplaceAll(text, "\r\n", "\n"), "\r", "\n")
	lines := strings.Split(normalized, "\n")
	if len(lines) > 0 && lines[len(lines)-1] == "" && hadTrailingNewline {
		lines = lines[:len(lines)-1]
	}

	userFormStart := -1
	userFormEnd := len(lines)
	for i, line := range lines {
		section, ok := tomlSectionName(line)
		if !ok {
			continue
		}
		if userFormStart >= 0 {
			userFormEnd = i
			break
		}
		if section == sectionName {
			userFormStart = i
		}
	}

	replacement := key + " = " + value
	if userFormStart >= 0 {
		for i := userFormStart + 1; i < userFormEnd; i++ {
			if tomlKeyName(lines[i]) == key {
				lines[i] = replacement
				return []byte(joinConfigLines(lines, newline, hadTrailingNewline))
			}
		}
		insertAt := userFormEnd
		lines = append(lines, "")
		copy(lines[insertAt+1:], lines[insertAt:])
		lines[insertAt] = replacement
		return []byte(joinConfigLines(lines, newline, hadTrailingNewline))
	}

	if len(lines) > 0 && strings.TrimSpace(lines[len(lines)-1]) != "" {
		lines = append(lines, "")
	}
	lines = append(lines, "["+sectionName+"]", replacement)
	return []byte(joinConfigLines(lines, newline, true))
}

func tomlSectionName(line string) (string, bool) {
	trimmed := strings.TrimSpace(line)
	if !strings.HasPrefix(trimmed, "[") {
		return "", false
	}
	end := strings.Index(trimmed, "]")
	if end < 0 {
		return "", false
	}
	rest := strings.TrimSpace(trimmed[end+1:])
	if rest != "" && !strings.HasPrefix(rest, "#") {
		return "", false
	}
	section := strings.TrimSpace(trimmed[1:end])
	if section == "" || strings.HasPrefix(section, "[") || strings.Contains(section, "]") {
		return "", false
	}
	return section, true
}

func tomlKeyName(line string) string {
	trimmed := strings.TrimSpace(line)
	if trimmed == "" || strings.HasPrefix(trimmed, "#") {
		return ""
	}
	key, _, ok := strings.Cut(trimmed, "=")
	if !ok {
		return ""
	}
	key = strings.TrimSpace(key)
	if unquoted, err := strconv.Unquote(key); err == nil {
		return unquoted
	}
	return key
}

func joinConfigLines(lines []string, newline string, trailing bool) string {
	out := strings.Join(lines, newline)
	if trailing && !strings.HasSuffix(out, newline) {
		out += newline
	}
	return out
}
