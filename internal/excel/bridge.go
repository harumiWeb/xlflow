package excel

import (
	"bytes"
	"context"
	"encoding/base64"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"time"
	"unicode"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	excelbridge "github.com/harumiWeb/xlflow/internal/excel/bridge"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/sourceinventory"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

type Runner struct {
	// HostOS is supplied by CLI execution after argument/source validation.
	// Empty leaves provider injection available to developer callers and tests.
	HostOS           string
	RootDir          string
	BridgeMode       string
	ConfigBridgeMode string
	Coordination     *coordination.Manager
	BorrowedLeases   *coordination.LeaseSet
}

var bridgeProviderForMode = func(root string, mode excelbridge.Mode) excelbridge.Provider {
	return excelbridge.DotNetProvider{RootDir: root}
}

type providerExecution struct {
	provider  excelbridge.Provider
	response  excelbridge.Response
	execErr   error
	decodeErr error
	result    *ScriptResult
}

func executeBridgeProvider(ctx context.Context, provider excelbridge.Provider, commandName string, args map[string]string) providerExecution {
	execution := providerExecution{provider: provider}
	execution.response, execution.execErr = provider.Execute(ctx, excelbridge.Request{Command: commandName, Args: args})
	if execution.execErr != nil {
		return execution
	}

	var result ScriptResult
	if err := json.Unmarshal(execution.response.Stdout, &result); err != nil {
		execution.decodeErr = err
		return execution
	}
	execution.result = &result
	return execution
}

func enrichDoctorDiagnostics(commandName string, requestedMode excelbridge.Mode, provider excelbridge.Provider, diagnostics any) any {
	if commandName != "doctor" || provider == nil {
		return diagnostics
	}

	diag := diagnosticsObjectMap(diagnostics)
	if len(diag) == 0 {
		diag = map[string]any{}
	}

	selected := provider.Name()

	diag["requested_bridge"] = string(requestedMode)
	diag["selected_bridge"] = selected
	diag["fallback"] = false
	diag["legacy"] = false
	return diag
}

func diagnosticsObjectMap(value any) map[string]any {
	if value == nil {
		return map[string]any{}
	}
	if typed, ok := value.(map[string]any); ok {
		return typed
	}
	data, err := json.Marshal(value)
	if err != nil {
		return map[string]any{}
	}
	var decoded map[string]any
	if err := json.Unmarshal(data, &decoded); err != nil {
		return map[string]any{}
	}
	if decoded == nil {
		return map[string]any{}
	}
	return decoded
}

type WorkbookRef struct {
	Path string `json:"path"`
}

type BackupRef struct {
	Path string `json:"path"`
}

type RunArgument struct {
	Type  string `json:"type"`
	Value string `json:"value"`
}

type FileDialogResponse struct {
	Kind      string   `json:"kind"`
	DialogID  string   `json:"dialog_id"`
	Values    []string `json:"values,omitempty"`
	Cancelled bool     `json:"cancelled,omitempty"`
}

type UIResponses struct {
	MsgBox     map[string]string
	Input      map[string]string
	FileDialog []FileDialogResponse
}

type UIStreamOptions struct {
	Enabled     bool
	RedactInput bool
}

type DebugStreamOptions struct {
	Enabled  bool
	PipeName string
}

type RunOptions struct {
	Macro               string
	WorkbookPath        string
	Args                []RunArgument
	UIResponses         UIResponses
	UIStream            UIStreamOptions
	DebugStream         DebugStreamOptions
	Save                bool
	SaveAs              string
	Mode                string
	RuntimeMode         string
	RuntimeSource       string
	Direct              bool
	Fast                bool
	Diagnostic          bool
	SuppressModalErrors bool
	Session             bool
	Timeout             time.Duration
	Keepalive           CommandOptions
}

type PushOptions struct {
	BackupMode  string
	Fast        bool
	ChangedOnly bool
	Session     bool
	NoSave      bool
	Keepalive   CommandOptions
	// SourceRoot, if set, overrides the configured source directories and
	// pushes only modules under this root. Other component dirs are cleared.
	SourceRoot string
}

type ExportImageOptions struct {
	WorkbookPath string
	Sheet        string
	Range        string
	OutPath      string
	OutputDir    string
	Name         string
	Format       string
	Overwrite    bool
	Session      bool
	Keepalive    CommandOptions
}

type FormExportImageOptions struct {
	Name        string
	OutPath     string
	Initializer string
	Overwrite   bool
	Session     bool
	Keepalive   CommandOptions
}

type FormWriteOptions struct {
	Action    string
	SpecPath  string
	Spec      forms.FormSpec
	Overwrite bool
	Session   bool
	NoSave    bool
	Keepalive CommandOptions
}

type EditEventMode string

const (
	EditEventKeep EditEventMode = "keep"
	EditEventOn   EditEventMode = "on"
	EditEventOff  EditEventMode = "off"
)

type EditCellOptions struct {
	WorkbookPath string
	Sheet        string
	Cell         string
	Value        *string
	Formula      *string
	Fill         string
	Events       EditEventMode
	Session      bool
	Keepalive    CommandOptions
}

type EditRangeOptions struct {
	WorkbookPath string
	Sheet        string
	Range        string
	Fill         string
	Clear        string
	Session      bool
	Keepalive    CommandOptions
}

type EditFormulaOptions struct {
	WorkbookPath string
	Sheet        string
	Range        string
	Formula      *string
	FormulaR1C1  *string
	Events       EditEventMode
	Calculate    bool
	Session      bool
	Keepalive    CommandOptions
}

type EditRowsOptions struct {
	WorkbookPath string
	Sheet        string
	Rows         string
	Height       float64
	Session      bool
	Keepalive    CommandOptions
}

type EditColumnsOptions struct {
	WorkbookPath string
	Sheet        string
	Columns      string
	Width        float64
	Session      bool
	Keepalive    CommandOptions
}

type EditSheetAddOptions struct {
	WorkbookPath string
	Name         string
	Before       string
	After        string
	IfMissing    bool
	Session      bool
	Keepalive    CommandOptions
}

type SessionCommandOptions struct {
	Session    bool
	Discard    bool
	AttachOpen bool
	Keepalive  CommandOptions
}

type MacrosOptions struct {
	Session      bool
	Keepalive    CommandOptions
	Entry        string
	RunnableOnly bool
}

type TestOptions struct {
	Session       bool
	Visible       bool
	Isolation     string
	NoSave        bool
	FailFast      bool
	MaxFailures   int
	RerunFailed   int
	Keepalive     CommandOptions
	RuntimeMode   string
	RuntimeSource string
	UIResponses   UIResponses
	UIStream      UIStreamOptions
	DebugStream   DebugStreamOptions
	ModuleFilter  string
	TagFilter     string
}

const (
	RuntimeModeInteractive = "interactive"
	RuntimeModeHeadless    = "headless"
	RuntimeModeCI          = "ci"
	RuntimeModeAgent       = "agent"
	RuntimeModeTest        = "test"

	RuntimeSourceCommand     = "command"
	RuntimeSourceEnvironment = "environment"
	RuntimeSourceDefault     = "default"
)

type RuntimeInfo struct {
	Mode   string
	Source string
}

func ResolveRunRuntimeInfo(mode string) RuntimeInfo {
	trimmed := strings.ToLower(strings.TrimSpace(mode))
	if trimmed == RuntimeModeHeadless || trimmed == RuntimeModeInteractive {
		return RuntimeInfo{Mode: trimmed, Source: RuntimeSourceCommand}
	}
	if envMode, ok := resolveRuntimeModeEnv(); ok {
		return RuntimeInfo{Mode: envMode, Source: RuntimeSourceEnvironment}
	}
	return RuntimeInfo{Mode: RuntimeModeInteractive, Source: RuntimeSourceDefault}
}

func ResolveTestRuntimeInfo() RuntimeInfo {
	return RuntimeInfo{Mode: RuntimeModeTest, Source: RuntimeSourceCommand}
}

func resolveRuntimeModeEnv() (string, bool) {
	raw, ok := os.LookupEnv("XLFLOW_MODE")
	if !ok {
		return "", false
	}
	switch strings.ToLower(strings.TrimSpace(raw)) {
	case RuntimeModeInteractive, RuntimeModeHeadless, RuntimeModeCI, RuntimeModeAgent, RuntimeModeTest:
		return strings.ToLower(strings.TrimSpace(raw)), true
	default:
		return "", false
	}
}

type InspectFormOptions struct {
	Name           string
	Basis          string
	Initializer    string
	StrictDesigner bool
	Session        bool
	Keepalive      CommandOptions
}

type InspectOptions struct {
	Target       string
	Sheet        string
	Address      string
	Limits       map[string]int
	IncludeStyle bool
	Session      bool
	Keepalive    CommandOptions
}

type SessionOptions struct {
	Action string
}

type CommandOptions struct {
	Stderr   io.Writer
	Progress bool
}

type ScriptLogs []string

func (l *ScriptLogs) UnmarshalJSON(data []byte) error {
	trimmed := bytes.TrimSpace(data)
	if bytes.Equal(trimmed, []byte("null")) {
		*l = nil
		return nil
	}

	var logs []string
	if err := json.Unmarshal(trimmed, &logs); err == nil {
		*l = ScriptLogs(logs)
		return nil
	}

	var single string
	if err := json.Unmarshal(trimmed, &single); err == nil {
		*l = ScriptLogs{single}
		return nil
	}

	return fmt.Errorf("expected logs to be a string array or single string, got %s", string(trimmed))
}

type ScriptResult struct {
	ProtocolVersion int             `json:"protocol_version,omitempty"`
	Status          string          `json:"status"`
	Command         string          `json:"command"`
	Error           *output.Error   `json:"error"`
	Logs            ScriptLogs      `json:"logs"`
	Diagnostics     any             `json:"diagnostics,omitempty"`
	Workbook        any             `json:"workbook,omitempty"`
	Backup          any             `json:"backup,omitempty"`
	Source          any             `json:"source,omitempty"`
	Bridge          any             `json:"bridge,omitempty"`
	Macro           any             `json:"macro,omitempty"`
	Macros          any             `json:"macros,omitempty"`
	Forms           any             `json:"forms,omitempty"`
	Tests           any             `json:"tests,omitempty"`
	TestRun         any             `json:"test_run,omitempty"`
	Runtime         any             `json:"runtime,omitempty"`
	GUIBoundaries   any             `json:"gui_boundaries,omitempty"`
	UI              any             `json:"ui,omitempty"`
	Session         any             `json:"session,omitempty"`
	Runner          any             `json:"runner,omitempty"`
	Analysis        any             `json:"analysis,omitempty"`
	Check           any             `json:"check,omitempty"`
	RunDiagnostic   any             `json:"run_diagnostic,omitempty"`
	PushDiagnostic  any             `json:"push_diagnostic,omitempty"`
	Target          any             `json:"target,omitempty"`
	Output          any             `json:"output,omitempty"`
	Build           any             `json:"build,omitempty"`
	Debug           any             `json:"debug,omitempty"`
	Spec            any             `json:"spec,omitempty"`
	Edit            any             `json:"edit,omitempty"`
	Warnings        any             `json:"warnings,omitempty"`
	Hints           any             `json:"hints,omitempty"`
	Inspect         any             `json:"inspect,omitempty"`
	DefaultEntry    string          `json:"default_entry,omitempty"`
	Suggestions     any             `json:"suggestions,omitempty"`
	Process         any             `json:"process,omitempty"`
	TypeDB          any             `json:"type_db,omitempty"`
	Recovery        *ScriptRecovery `json:"recovery,omitempty"`
}

type ScriptRecovery struct {
	Required         bool                  `json:"required"`
	Reason           string                `json:"reason,omitempty"`
	Operation        string                `json:"operation,omitempty"`
	ExcelPID         int                   `json:"excel_pid,omitempty"`
	WorkerPID        int                   `json:"worker_pid,omitempty"`
	CleanupConfirmed bool                  `json:"cleanup_confirmed"`
	Session          RecoverySessionResult `json:"session,omitempty"`
}

type RecoverySessionResult struct {
	Active bool   `json:"active"`
	Owner  string `json:"owner,omitempty"`
}

type ProcessListOptions struct {
	Action string
}

type ProcessCleanupOptions struct {
	Action string
	PID    int
	Auto   bool
	All    bool
}

type UIButtonAddOptions struct {
	Sheet       string
	Cell        string
	Text        string
	Macro       string
	ID          string
	Width       int
	Height      int
	CreateSheet bool
	VerifyMacro bool
	Session     bool
}

type UIButtonListOptions struct {
	Sheet   string
	Session bool
}

type UIButtonRemoveOptions struct {
	Sheet   string
	ID      string
	Session bool
}

type DoctorOptions struct {
	CheckWorkbook bool
	Keepalive     CommandOptions
}

type TypeDBImportOptions struct {
	ReferenceWorkbook string
	OutputDir         string
	GeneratorVersion  string
	CatalogRevision   int
	Libraries         []string
	Keepalive         CommandOptions
}

func (r Runner) Doctor(cfg config.Config, opts ...CommandOptions) (output.Envelope, int, error) {
	doctorOpts := DoctorOptions{}
	if len(opts) > 0 {
		doctorOpts.Keepalive = opts[0]
	}
	return r.DoctorWithOptions(cfg, doctorOpts)
}

func (r Runner) DoctorWithOptions(cfg config.Config, opts DoctorOptions) (output.Envelope, int, error) {
	args := map[string]string{
		"Visible":       strconv.FormatBool(cfg.Excel.Visible),
		"CheckWorkbook": strconv.FormatBool(opts.CheckWorkbook),
	}
	if opts.CheckWorkbook {
		args["WorkbookPath"] = workbookPath(r.RootDir, cfg.Excel.Path)
	}
	return r.run("doctor", args, opts.Keepalive)
}

func (r Runner) TypeDBImport(opts TypeDBImportOptions) (output.Envelope, int, error) {
	libraries := opts.Libraries
	if len(libraries) == 0 {
		libraries = []string{"excel"}
	}
	args := map[string]string{
		"OutputDir":        opts.OutputDir,
		"GeneratorVersion": opts.GeneratorVersion,
		"CatalogRevision":  strconv.Itoa(opts.CatalogRevision),
		"Libraries":        strings.Join(libraries, ","),
	}
	if opts.ReferenceWorkbook != "" {
		args["ReferenceWorkbook"] = workbookPath(r.RootDir, opts.ReferenceWorkbook)
		// A distinct operation makes an older bridge reject capture before it
		// can interpret the request as a destructive registry refresh.
		env, code, err := r.run("type-db-reference-capture-v2", args, opts.Keepalive)
		if err == nil && code == output.ExitSuccess {
			metadata, ok := env.TypeDB.(map[string]any)
			inventoryPath, pathOK := metadata["reference_inventory_path"].(string)
			generation, genOK := metadata["generation"].(string)
			digest, digestOK := metadata["reference_inventory_sha256"].(string)
			_, genErr := hex.DecodeString(generation)
			_, digestErr := hex.DecodeString(digest)
			if !ok || metadata["reference_capture"] != "supervised-v2" || metadata["publication"] != "generation-v1" || !genOK || len(generation) != 32 || genErr != nil || generation != strings.ToLower(generation) || !digestOK || len(digest) != 64 || digestErr != nil || !pathOK || filepath.Base(strings.ReplaceAll(inventoryPath, `\`, "/")) != "reference-inventory."+generation+".json" {
				return output.Failure("type-db-reference-capture", output.Error{Code: "type_db_capture_protocol_invalid", Source: "xlflow", Message: "Excel bridge did not confirm supervised reference capture; install a matching CLI and ExcelBridge"}), output.ExitEnvironment, nil
			}
		}
		return env, code, err
	}
	return r.run("type-db-import-v2", args, opts.Keepalive)
}

func (r Runner) New(workbook string, opts ...CommandOptions) (output.Envelope, int, error) {
	return r.run("new", map[string]string{
		"WorkbookPath": workbookPath(r.RootDir, workbook),
	}, opts...)
}

func (r Runner) Pull(cfg config.Config, opts ...CommandOptions) (output.Envelope, int, error) {
	cmdOpts := SessionCommandOptions{}
	if len(opts) > 0 {
		cmdOpts.Keepalive = opts[0]
	}
	return r.PullWithOptions(cfg, cmdOpts)
}

func (r Runner) PullWithOptions(cfg config.Config, opts SessionCommandOptions) (output.Envelope, int, error) {
	return r.run("pull", buildPullScriptArgs(r.RootDir, cfg, opts), opts.Keepalive)
}

func (r Runner) Push(cfg config.Config, opts ...CommandOptions) (output.Envelope, int, error) {
	pushOpts := PushOptions{BackupMode: "always"}
	if len(opts) > 0 {
		pushOpts.Keepalive = opts[0]
	}
	return r.PushWithOptions(cfg, pushOpts)
}

func (r Runner) PushWithOptions(cfg config.Config, opts PushOptions) (output.Envelope, int, error) {
	if opts.SourceRoot == "" {
		components, canonicalNames, err := discoverPushCompilerInputs(r.RootDir, cfg)
		if err != nil {
			return output.Failure("push", output.Error{Code: "push_source_inventory_failed", Message: err.Error(), Source: "xlflow", Phase: "prepare_sources"}), output.ExitValidation, nil
		}
		if len(canonicalNames) > 0 {
			return r.pushCanonicalForms(cfg, opts, components, canonicalNames)
		}
	}
	return r.run("push", buildPushScriptArgs(r.RootDir, cfg, opts), opts.Keepalive)
}

func buildPushScriptArgs(root string, cfg config.Config, opts PushOptions) map[string]string {
	backupMode := opts.BackupMode
	if backupMode == "" {
		backupMode = "always"
	}
	changedOnly := opts.ChangedOnly
	if opts.Fast {
		backupMode = "never"
		changedOnly = true
	}
	modulesDir := filepath.Join(root, cfg.Src.Modules)
	classesDir := filepath.Join(root, cfg.Src.Classes)
	formsDir := filepath.Join(root, cfg.Src.Forms)
	workbookDir := filepath.Join(root, cfg.Src.Workbook)
	if opts.SourceRoot != "" {
		modulesDir = opts.SourceRoot
		classesDir = ""
		formsDir = ""
		workbookDir = ""
	}
	return map[string]string{
		"WorkbookPath":            workbookPath(root, cfg.Excel.Path),
		"ModulesDir":              modulesDir,
		"ClassesDir":              classesDir,
		"FormsDir":                formsDir,
		"WorkbookDir":             workbookDir,
		"CodeSource":              cfg.UserForm.CodeSource,
		"BackupRoot":              filepath.Join(root, ".xlflow", "backups"),
		"Folders":                 strconv.FormatBool(cfg.VBA.Folders),
		"FolderAnnotation":        cfg.VBA.FolderAnnotation,
		"DefaultComponentFolders": strconv.FormatBool(cfg.VBA.DefaultComponentFolders),
		"LineNumbersEnabled":      strconv.FormatBool(cfg.VBA.LineNumbers.Enabled),
		"StatePath":               filepath.Join(root, ".xlflow", "state", "push.json"),
		"Visible":                 strconv.FormatBool(cfg.Excel.Visible),
		"BackupMode":              backupMode,
		"ChangedOnly":             strconv.FormatBool(changedOnly),
		"UseSession":              strconv.FormatBool(opts.Session),
		"NoSave":                  strconv.FormatBool(opts.NoSave),
		"MetadataPath":            filepath.Join(root, ".xlflow", "session.json"),
	}
}

func (r Runner) pushCanonicalForms(cfg config.Config, opts PushOptions, components []sourceinventory.Component, canonicalNames []string) (resultEnv output.Envelope, resultCode int, resultErr error) {
	tempDir, err := os.MkdirTemp("", "xlflow-push-compiler-")
	if err != nil {
		return output.Failure("push", output.Error{Code: "push_stage_failed", Message: err.Error(), Source: "xlflow", Phase: "prepare_compiler"}), output.ExitEnvironment, nil
	}
	defer func() { _ = os.RemoveAll(tempDir) }()
	preparedPath, compiledPath := compilerWorkbookPaths(tempDir, workbookPath(r.RootDir, cfg.Excel.Path))
	namesJSON, err := json.Marshal(canonicalNames)
	if err != nil {
		return output.Failure("push", output.Error{Code: "push_stage_failed", Message: err.Error(), Source: "xlflow", Phase: "prepare_compiler"}), output.ExitEnvironment, nil
	}
	namesJSON64 := base64.StdEncoding.EncodeToString(namesJSON)
	picturePaths := make([]string, 0)
	for _, component := range components {
		for _, artifact := range component.Related {
			if artifact.Role == sourceinventory.ArtifactRolePicture {
				path := artifact.AbsolutePath
				if path == "" {
					path = filepath.Join(r.RootDir, filepath.FromSlash(artifact.Path))
				}
				picturePaths = append(picturePaths, path)
			}
		}
	}
	picturesJSON, err := json.Marshal(picturePaths)
	if err != nil {
		return output.Failure("push", output.Error{Code: "push_stage_failed", Message: err.Error(), Source: "xlflow", Phase: "prepare_compiler"}), output.ExitEnvironment, nil
	}
	picturesJSON64 := base64.StdEncoding.EncodeToString(picturesJSON)
	prepareArgs := buildPushScriptArgs(r.RootDir, cfg, opts)
	prepareArgs["Phase"] = "prepare"
	prepareArgs["PreparedWorkbookPath"] = preparedPath
	prepareArgs["CanonicalFormNamesJson64"] = namesJSON64
	prepareArgs["CanonicalPicturePathsJson64"] = picturesJSON64
	lease, ownsLease, failure := r.beginBridgeTransaction("push", prepareArgs)
	if failure != nil {
		return failure.env, failure.exitCode, nil
	}
	if ownsLease && lease != nil {
		defer func() { releaseLeaseInto(lease, &resultEnv) }()
	}
	prepared, code, runErr := r.runCoordinatedBridge("push", prepareArgs, opts.Keepalive, lease)
	if runErr != nil || code != output.ExitSuccess || prepared.Status != output.StatusOK {
		return prepared, code, runErr
	}
	defer func() {
		resultEnv.Warnings = appendEnvelopeObjects(resultEnv.Warnings, envelopeWarningMaps(prepared.Warnings))
	}()
	baseline, err := os.ReadFile(preparedPath)
	if err != nil {
		return output.Failure("push", output.Error{Code: "push_stage_failed", Message: fmt.Sprintf("read prepared workbook copy: %v", err), Source: "xlflow", Phase: "compile_canonical_forms"}), output.ExitEnvironment, nil
	}
	compiled, err := compileTemplateWorkbook(baseline, pushPackSources(components, cfg.UserForm.CodeSource))
	if err != nil {
		return output.Failure("push", output.Error{Code: "push_canonical_compile_failed", Message: err.Error(), Source: "xlflow", Phase: "compile_canonical_forms"}), output.ExitValidation, nil
	}
	if err := os.WriteFile(compiledPath, compiled, 0o600); err != nil {
		return output.Failure("push", output.Error{Code: "push_stage_failed", Message: fmt.Sprintf("write compiled workbook copy: %v", err), Source: "xlflow", Phase: "compile_canonical_forms"}), output.ExitEnvironment, nil
	}
	importArgs := buildPushScriptArgs(r.RootDir, cfg, opts)
	importArgs["Phase"] = "import"
	importArgs["CompiledWorkbookPath"] = compiledPath
	importArgs["CanonicalFormNamesJson64"] = namesJSON64
	importArgs["CanonicalPicturePathsJson64"] = picturesJSON64
	env, code, runErr := r.runCoordinatedBridge("push", importArgs, opts.Keepalive, lease)
	env.Command = "push"
	return env, code, runErr
}

// Build delegates a previously resolved source plan to the Excel bridge.
func (r Runner) Build(cfg config.Config, planJSON64, baseWorkbook, outputWorkbook string, opts ...CommandOptions) (output.Envelope, int, error) {
	keepalive := CommandOptions{}
	if len(opts) > 0 {
		keepalive = opts[0]
	}
	return r.run("build", map[string]string{
		"ProjectRoot":         r.RootDir,
		"WorkbookPath":        baseWorkbook,
		"BaseWorkbookPath":    baseWorkbook,
		"OutputWorkbookPath":  outputWorkbook,
		"PlanJson64":          planJSON64,
		"CodeSource":          cfg.UserForm.CodeSource,
		"Visible":             strconv.FormatBool(cfg.Excel.Visible),
		"MetadataPath":        filepath.Join(r.RootDir, ".xlflow", "session.json"),
		"SessionWorkbookPath": workbookPath(r.RootDir, cfg.Excel.Path),
	}, keepalive)
}

func buildPullScriptArgs(root string, cfg config.Config, opts SessionCommandOptions) map[string]string {
	return map[string]string{
		"WorkbookPath":            workbookPath(root, cfg.Excel.Path),
		"ModulesDir":              filepath.Join(root, cfg.Src.Modules),
		"ClassesDir":              filepath.Join(root, cfg.Src.Classes),
		"FormsDir":                filepath.Join(root, cfg.Src.Forms),
		"WorkbookDir":             filepath.Join(root, cfg.Src.Workbook),
		"CodeSource":              cfg.UserForm.CodeSource,
		"Folders":                 strconv.FormatBool(cfg.VBA.Folders),
		"FolderAnnotation":        cfg.VBA.FolderAnnotation,
		"DefaultComponentFolders": strconv.FormatBool(cfg.VBA.DefaultComponentFolders),
		"LineNumbersEnabled":      strconv.FormatBool(cfg.VBA.LineNumbers.Enabled),
		"Visible":                 strconv.FormatBool(cfg.Excel.Visible),
		"UseSession":              strconv.FormatBool(opts.Session),
		"AttachOpenWorkbook":      strconv.FormatBool(opts.AttachOpen),
		"MetadataPath":            filepath.Join(root, ".xlflow", "session.json"),
	}
}

func buildRunScriptArgs(root string, cfg config.Config, opts RunOptions) (map[string]string, error) {
	workbook := cfg.Excel.Path
	if opts.WorkbookPath != "" {
		workbook = opts.WorkbookPath
	}
	args := opts.Args
	if args == nil {
		args = []RunArgument{}
	}
	argsJSON, err := json.Marshal(args)
	if err != nil {
		return nil, err
	}
	// Base64-encode the JSON to preserve the existing bridge payload contract.
	argsJSON64 := base64.StdEncoding.EncodeToString(argsJSON)
	scriptArgs := map[string]string{
		"WorkbookPath":            workbookPath(root, workbook),
		"MacroName":               opts.Macro,
		"MacroArgsJSON":           string(argsJSON64),
		"Visible":                 strconv.FormatBool(cfg.Excel.Visible),
		"DisplayAlerts":           strconv.FormatBool(cfg.Excel.DisplayAlerts),
		"SaveWorkbook":            strconv.FormatBool(opts.Save),
		"Direct":                  strconv.FormatBool(opts.Direct || (opts.Fast && len(args) == 0 && !opts.Diagnostic)),
		"Diagnostic":              strconv.FormatBool(opts.Diagnostic),
		"SuppressModalErrors":     strconv.FormatBool(opts.SuppressModalErrors),
		"UseSession":              strconv.FormatBool(opts.Session),
		"MetadataPath":            filepath.Join(root, ".xlflow", "session.json"),
		"ModulesDir":              filepath.Join(root, cfg.Src.Modules),
		"ClassesDir":              filepath.Join(root, cfg.Src.Classes),
		"FormsDir":                filepath.Join(root, cfg.Src.Forms),
		"WorkbookDir":             filepath.Join(root, cfg.Src.Workbook),
		"CodeSource":              cfg.UserForm.CodeSource,
		"Folders":                 strconv.FormatBool(cfg.VBA.Folders),
		"FolderAnnotation":        cfg.VBA.FolderAnnotation,
		"DefaultComponentFolders": strconv.FormatBool(cfg.VBA.DefaultComponentFolders),
	}
	if strings.TrimSpace(opts.RuntimeMode) != "" {
		scriptArgs["RuntimeMode"] = strings.TrimSpace(opts.RuntimeMode)
	}
	if strings.TrimSpace(opts.RuntimeSource) != "" {
		scriptArgs["RuntimeSource"] = strings.TrimSpace(opts.RuntimeSource)
	}
	if len(opts.UIResponses.MsgBox) > 0 {
		msgBoxJSON, err := json.Marshal(opts.UIResponses.MsgBox)
		if err != nil {
			return nil, err
		}
		scriptArgs["MsgBoxResponsesJSON"] = base64.StdEncoding.EncodeToString(msgBoxJSON)
	}
	if len(opts.UIResponses.Input) > 0 {
		inputJSON, err := json.Marshal(opts.UIResponses.Input)
		if err != nil {
			return nil, err
		}
		scriptArgs["InputResponsesJSON"] = base64.StdEncoding.EncodeToString(inputJSON)
	}
	if len(opts.UIResponses.FileDialog) > 0 {
		fileDialogJSON, err := json.Marshal(opts.UIResponses.FileDialog)
		if err != nil {
			return nil, err
		}
		scriptArgs["FileDialogResponsesJSON"] = base64.StdEncoding.EncodeToString(fileDialogJSON)
	}
	if opts.UIStream.Enabled {
		scriptArgs["UIStreamEnabled"] = strconv.FormatBool(true)
		scriptArgs["UIStreamRedactInput"] = strconv.FormatBool(opts.UIStream.RedactInput)
	}
	if opts.DebugStream.Enabled {
		scriptArgs["DebugStreamEnabled"] = strconv.FormatBool(true)
		if strings.TrimSpace(opts.DebugStream.PipeName) != "" {
			scriptArgs["DebugStreamPipeName"] = strings.TrimSpace(opts.DebugStream.PipeName)
		}
	}
	if opts.Mode == "interactive" {
		scriptArgs["Visible"] = "true"
		scriptArgs["DisplayAlerts"] = "true"
	}
	if opts.Timeout > 0 {
		scriptArgs["TimeoutSeconds"] = strconv.Itoa(int(opts.Timeout.Seconds()))
	}
	if opts.SaveAs != "" {
		scriptArgs["SaveAsPath"] = workbookPath(root, opts.SaveAs)
	}
	return scriptArgs, nil
}

func (r Runner) Session(cfg config.Config, action string, opts ...SessionCommandOptions) (output.Envelope, int, error) {
	cmdOpts := SessionCommandOptions{}
	if len(opts) > 0 {
		cmdOpts = opts[0]
	}
	return r.run("session", map[string]string{
		"Action":       action,
		"WorkbookPath": workbookPath(r.RootDir, cfg.Excel.Path),
		"MetadataPath": filepath.Join(r.RootDir, ".xlflow", "session.json"),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Discard":      strconv.FormatBool(cmdOpts.Discard),
	}, cmdOpts.Keepalive)
}

func (r Runner) SessionAttach(cfg config.Config, opts ...CommandOptions) (output.Envelope, int, error) {
	cmdOpts := CommandOptions{}
	if len(opts) > 0 {
		cmdOpts = opts[0]
	}
	return r.run("session", map[string]string{
		"Action":       "attach",
		"WorkbookPath": workbookPath(r.RootDir, cfg.Excel.Path),
		"MetadataPath": filepath.Join(r.RootDir, ".xlflow", "session.json"),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
	}, cmdOpts)
}

func (r Runner) SaveSession(cfg config.Config, opts ...SessionCommandOptions) (output.Envelope, int, error) {
	cmdOpts := SessionCommandOptions{}
	if len(opts) > 0 {
		cmdOpts = opts[0]
	}
	return r.run("session", map[string]string{
		"Action":       "save",
		"WorkbookPath": workbookPath(r.RootDir, cfg.Excel.Path),
		"MetadataPath": filepath.Join(r.RootDir, ".xlflow", "session.json"),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"UseSession":   strconv.FormatBool(cmdOpts.Session),
	}, cmdOpts.Keepalive)
}

func (r Runner) RunnerModule(cfg config.Config, action string, opts ...CommandOptions) (output.Envelope, int, error) {
	cmdOpts := CommandOptions{}
	if len(opts) > 0 {
		cmdOpts = opts[0]
	}
	return r.run("runner", map[string]string{
		"Action":       action,
		"WorkbookPath": workbookPath(r.RootDir, cfg.Excel.Path),
		"MetadataPath": filepath.Join(r.RootDir, ".xlflow", "session.json"),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
	}, cmdOpts)
}

func (r Runner) Run(cfg config.Config, opts RunOptions) (output.Envelope, int, error) {
	scriptArgs, err := buildRunScriptArgs(r.RootDir, cfg, opts)
	if err != nil {
		return output.Failure("run", output.Error{Code: "run_args_invalid", Message: err.Error(), Source: "xlflow"}), output.ExitConfig, nil
	}
	return r.runWithOptions("run", scriptArgs, commandRunOptions{
		Timeout:   opts.Timeout,
		Keepalive: opts.Keepalive,
	})
}

func (r Runner) Attach(cfg config.Config, active bool, opts ...CommandOptions) (output.Envelope, int, error) {
	if !active {
		return output.Failure("attach", output.Error{Code: "attach_args_invalid", Message: "--active is required for attach in this version", Source: "xlflow"}), output.ExitConfig, nil
	}
	return r.run("attach", map[string]string{
		"WorkbookPath": workbookPath(r.RootDir, cfg.Excel.Path),
		"Active":       strconv.FormatBool(active),
	}, opts...)
}

func (r Runner) Test(cfg config.Config, filter string, opts ...CommandOptions) (output.Envelope, int, error) {
	cmdOpts := TestOptions{}
	if len(opts) > 0 {
		cmdOpts.Keepalive = opts[0]
	}
	return r.TestWithOptions(cfg, filter, cmdOpts)
}

func (r Runner) TestWithOptions(cfg config.Config, filter string, opts TestOptions) (output.Envelope, int, error) {
	return r.run("test", buildTestScriptArgs(r.RootDir, cfg, filter, opts), opts.Keepalive)
}

func buildTestScriptArgs(root string, cfg config.Config, filter string, opts TestOptions) map[string]string {
	isolation := strings.TrimSpace(opts.Isolation)
	if isolation == "" {
		isolation = "none"
	}
	workbook := workbookPath(root, cfg.Excel.Path)
	args := map[string]string{
		"WorkbookPath":       workbook,
		"SourceWorkbookPath": workbook,
		"ProjectRoot":        root,
		"TempRunRoot":        filepath.Join(root, ".xlflow", "test-runs"),
		"Filter":             filter,
		"Visible":            strconv.FormatBool(cfg.Excel.Visible || opts.Visible),
		"UseSession":         strconv.FormatBool(opts.Session),
		"Isolation":          isolation,
		"NoSave":             strconv.FormatBool(opts.NoSave),
		"FailFast":           strconv.FormatBool(opts.FailFast),
		"MaxFailures":        strconv.Itoa(opts.MaxFailures),
		"RerunFailed":        strconv.Itoa(opts.RerunFailed),
		"DisableAutoSession": strconv.FormatBool(true),
		"MetadataPath":       filepath.Join(root, ".xlflow", "session.json"),
	}
	if strings.TrimSpace(opts.RuntimeMode) != "" {
		args["RuntimeMode"] = strings.TrimSpace(opts.RuntimeMode)
	}
	if strings.TrimSpace(opts.RuntimeSource) != "" {
		args["RuntimeSource"] = strings.TrimSpace(opts.RuntimeSource)
	}
	if len(opts.UIResponses.MsgBox) > 0 {
		if msgBoxJSON, err := json.Marshal(opts.UIResponses.MsgBox); err == nil {
			args["MsgBoxResponsesJSON"] = base64.StdEncoding.EncodeToString(msgBoxJSON)
		}
	}
	if len(opts.UIResponses.Input) > 0 {
		if inputJSON, err := json.Marshal(opts.UIResponses.Input); err == nil {
			args["InputResponsesJSON"] = base64.StdEncoding.EncodeToString(inputJSON)
		}
	}
	if len(opts.UIResponses.FileDialog) > 0 {
		if fileDialogJSON, err := json.Marshal(opts.UIResponses.FileDialog); err == nil {
			args["FileDialogResponsesJSON"] = base64.StdEncoding.EncodeToString(fileDialogJSON)
		}
	}
	if opts.UIStream.Enabled {
		args["UIStreamEnabled"] = strconv.FormatBool(true)
		args["UIStreamRedactInput"] = strconv.FormatBool(opts.UIStream.RedactInput)
	}
	if opts.DebugStream.Enabled {
		args["DebugStreamEnabled"] = strconv.FormatBool(true)
		if strings.TrimSpace(opts.DebugStream.PipeName) != "" {
			args["DebugStreamPipeName"] = strings.TrimSpace(opts.DebugStream.PipeName)
		}
	}
	if strings.TrimSpace(opts.ModuleFilter) != "" {
		args["ModuleFilter"] = strings.TrimSpace(opts.ModuleFilter)
	}
	if strings.TrimSpace(opts.TagFilter) != "" {
		args["TagFilter"] = strings.TrimSpace(opts.TagFilter)
	}
	return args
}

func (r Runner) Macros(cfg config.Config, opts ...CommandOptions) (output.Envelope, int, error) {
	cmdOpts := CommandOptions{}
	if len(opts) > 0 {
		cmdOpts = opts[0]
	}
	return r.MacrosWithOptions(cfg, MacrosOptions{Keepalive: cmdOpts})
}

func (r Runner) MacrosWithOptions(cfg config.Config, opts MacrosOptions) (output.Envelope, int, error) {
	return r.run("macros", map[string]string{
		"WorkbookPath": workbookPath(r.RootDir, cfg.Excel.Path),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(r.RootDir, ".xlflow", "session.json"),
		"Entry":        opts.Entry,
		"RunnableOnly": strconv.FormatBool(opts.RunnableOnly),
	}, opts.Keepalive)
}

func (r Runner) ListForms(cfg config.Config, opts SessionCommandOptions) (output.Envelope, int, error) {
	return r.run("list", buildListFormsScriptArgs(r.RootDir, cfg, opts), opts.Keepalive)
}

func (r Runner) InspectForm(cfg config.Config, opts InspectFormOptions) (resultEnv output.Envelope, resultCode int, resultErr error) {
	args := buildInspectFormScriptArgs(r.RootDir, cfg, opts)
	basis := strings.ToLower(strings.TrimSpace(opts.Basis))
	var snapshotDir string
	if basis == "designer" || basis == "both" {
		var err error
		snapshotDir, err = os.MkdirTemp("", "xlflow-inspect-form-snapshot-")
		if err != nil {
			return output.Failure("inspect", output.Error{
				Code:    "inspect_form_snapshot_failed",
				Message: fmt.Sprintf("create private workbook snapshot directory: %v", err),
				Source:  "xlflow",
				Phase:   "prepare_snapshot",
			}), output.ExitEnvironment, nil
		}
		defer func() { _ = os.RemoveAll(snapshotDir) }()
		args["PrivateSnapshotWorkbookPath"] = filepath.Join(snapshotDir, "snapshot.xlsm")
	}

	lease, ownsLease, failure := r.beginBridgeTransaction("inspect-form", args)
	if failure != nil {
		failure.env.Command = "inspect"
		return failure.env, failure.exitCode, nil
	}
	if ownsLease && lease != nil {
		defer func() { releaseLeaseInto(lease, &resultEnv) }()
	}
	env, code, err := r.runCoordinatedBridge("inspect-form", args, opts.Keepalive, lease)
	env.Command = "inspect"
	if err != nil || code != output.ExitSuccess || env.Status != output.StatusOK || snapshotDir == "" {
		return env, code, err
	}
	if err := projectPersistedFormDimensions(filepath.Join(snapshotDir, "snapshot.xlsm"), opts.Name, basis, &env.Forms); err != nil {
		return output.Failure("inspect", output.Error{
			Code:    "inspect_form_snapshot_failed",
			Message: err.Error(),
			Source:  "xlflow",
			Phase:   "read_persisted_form_dimensions",
		}), output.ExitValidation, nil
	}
	return env, code, err
}

func (r Runner) Inspect(cfg config.Config, opts InspectOptions) (output.Envelope, int, error) {
	env, code, err := r.run("inspect", buildInspectScriptArgs(r.RootDir, cfg, opts), opts.Keepalive)
	env.Command = "inspect"
	return env, code, err
}

func (r Runner) FormExportImage(cfg config.Config, opts FormExportImageOptions) (output.Envelope, int, error) {
	scriptArgs, err := buildFormExportImageScriptArgs(r.RootDir, cfg, opts)
	if err != nil {
		code, exitCode := formExportImageArgFailure(err)
		return output.Failure("form export-image", output.Error{Code: code, Message: err.Error(), Source: "xlflow"}), exitCode, nil
	}
	env, code, runErr := r.run("form-export-image", scriptArgs, opts.Keepalive)
	env.Command = "form export-image"
	return env, code, runErr
}

func (r Runner) FormWrite(cfg config.Config, opts FormWriteOptions) (output.Envelope, int, error) {
	return r.formWriteWithCompiler(cfg, opts, compileFormWriteWorkbook)
}

func (r Runner) formWriteWithCompiler(
	cfg config.Config,
	opts FormWriteOptions,
	compile func(string, config.Config, []byte, FormWriteOptions) ([]byte, error),
) (resultEnv output.Envelope, resultCode int, resultErr error) {
	opts.Action = strings.ToLower(strings.TrimSpace(opts.Action))
	scriptArgs, err := buildFormWriteScriptArgs(r.RootDir, cfg, opts)
	if err != nil {
		code, exitCode := formWriteArgFailure(err, opts.Action)
		return output.Failure("form "+opts.Action, output.Error{Code: code, Message: err.Error(), Source: "xlflow"}), exitCode, nil
	}
	tempDir, err := os.MkdirTemp("", "xlflow-form-write-")
	if err != nil {
		return output.Failure("form "+opts.Action, output.Error{Code: "form_write_stage_failed", Message: err.Error(), Source: "xlflow", Phase: "prepare_compiler"}), output.ExitEnvironment, nil
	}
	defer func() { _ = os.RemoveAll(tempDir) }()
	preparedPath, compiledPath := compilerWorkbookPaths(tempDir, scriptArgs["WorkbookPath"])
	scriptArgs["Phase"] = "prepare"
	scriptArgs["PreparedWorkbookPath"] = preparedPath
	lease, ownsLease, failure := r.beginBridgeTransaction("form-write", scriptArgs)
	if failure != nil {
		return failure.env, failure.exitCode, nil
	}
	if ownsLease && lease != nil {
		defer func() { releaseLeaseInto(lease, &resultEnv) }()
	}
	prepared, code, runErr := r.runCoordinatedBridge("form-write", scriptArgs, opts.Keepalive, lease)
	if runErr != nil || code != output.ExitSuccess || prepared.Status != output.StatusOK {
		prepared.Command = "form " + opts.Action
		return prepared, code, runErr
	}
	defer func() {
		resultEnv.Warnings = appendEnvelopeObjects(resultEnv.Warnings, envelopeWarningMaps(prepared.Warnings))
	}()
	baseline, err := os.ReadFile(preparedPath)
	if err != nil {
		return output.Failure("form "+opts.Action, output.Error{Code: "form_write_stage_failed", Message: fmt.Sprintf("read prepared workbook copy: %v", err), Source: "xlflow", Phase: "compile_form"}), output.ExitEnvironment, nil
	}
	compiled, err := compile(r.RootDir, cfg, baseline, opts)
	if err != nil {
		return output.Failure("form "+opts.Action, output.Error{Code: "form_write_compile_failed", Message: err.Error(), Source: "xlflow", Phase: "compile_form"}), output.ExitValidation, nil
	}
	if err := os.WriteFile(compiledPath, compiled, 0o600); err != nil {
		return output.Failure("form "+opts.Action, output.Error{Code: "form_write_stage_failed", Message: fmt.Sprintf("write compiled workbook copy: %v", err), Source: "xlflow", Phase: "compile_form"}), output.ExitEnvironment, nil
	}
	scriptArgs["Phase"] = "import"
	scriptArgs["CompiledWorkbookPath"] = compiledPath
	delete(scriptArgs, "PreparedWorkbookPath")
	env, code, runErr := r.runCoordinatedBridge("form-write", scriptArgs, opts.Keepalive, lease)
	env.Command = "form " + opts.Action
	return env, code, runErr
}

func buildListFormsScriptArgs(root string, cfg config.Config, opts SessionCommandOptions) map[string]string {
	return map[string]string{
		"Action":                  "forms",
		"WorkbookPath":            workbookPath(root, cfg.Excel.Path),
		"FormsDir":                filepath.Join(root, cfg.Src.Forms),
		"ModulesDir":              filepath.Join(root, cfg.Src.Modules),
		"ClassesDir":              filepath.Join(root, cfg.Src.Classes),
		"WorkbookDir":             filepath.Join(root, cfg.Src.Workbook),
		"ProjectRoot":             root,
		"Folders":                 strconv.FormatBool(cfg.VBA.Folders),
		"FolderAnnotation":        cfg.VBA.FolderAnnotation,
		"DefaultComponentFolders": strconv.FormatBool(cfg.VBA.DefaultComponentFolders),
		"Visible":                 strconv.FormatBool(cfg.Excel.Visible),
		"UseSession":              strconv.FormatBool(opts.Session),
		"MetadataPath":            filepath.Join(root, ".xlflow", "session.json"),
	}
}

func buildInspectFormScriptArgs(root string, cfg config.Config, opts InspectFormOptions) map[string]string {
	return map[string]string{
		"WorkbookPath":   workbookPath(root, cfg.Excel.Path),
		"Visible":        strconv.FormatBool(cfg.Excel.Visible),
		"UseSession":     strconv.FormatBool(opts.Session),
		"MetadataPath":   filepath.Join(root, ".xlflow", "session.json"),
		"FormName":       opts.Name,
		"Basis":          opts.Basis,
		"StrictDesigner": strconv.FormatBool(opts.StrictDesigner),
		"Initializer":    opts.Initializer,
	}
}

func buildInspectScriptArgs(root string, cfg config.Config, opts InspectOptions) map[string]string {
	args := map[string]string{
		"WorkbookPath": workbookPath(root, cfg.Excel.Path),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
		"Target":       opts.Target,
		"Sheet":        opts.Sheet,
		"Address":      opts.Address,
		"IncludeStyle": strconv.FormatBool(opts.IncludeStyle),
		"MaxRows":      strconv.Itoa(opts.Limits["max_rows"]),
		"MaxCols":      strconv.Itoa(opts.Limits["max_cols"]),
	}
	return args
}

type formExportImageResolvedOutput struct {
	Path string
}

type formWriteArgError struct {
	code     string
	message  string
	exitCode int
}

func (e formWriteArgError) Error() string {
	return e.message
}

type formExportImageArgError struct {
	code     string
	message  string
	exitCode int
}

func (e formExportImageArgError) Error() string {
	return e.message
}

func formExportImageArgFailure(err error) (string, int) {
	var argErr formExportImageArgError
	if errors.As(err, &argErr) {
		return argErr.code, argErr.exitCode
	}
	return "form_export_image_args_invalid", output.ExitConfig
}

func formWriteArgFailure(err error, action string) (string, int) {
	var argErr formWriteArgError
	if errors.As(err, &argErr) {
		return argErr.code, argErr.exitCode
	}
	switch action {
	case "apply":
		return "form_apply_args_invalid", output.ExitConfig
	default:
		return "form_build_args_invalid", output.ExitConfig
	}
}

func buildFormExportImageScriptArgs(root string, cfg config.Config, opts FormExportImageOptions) (map[string]string, error) {
	resolvedOutput, err := resolveFormExportImageOutput(root, opts)
	if err != nil {
		return nil, err
	}
	return map[string]string{
		"WorkbookPath": workbookPath(root, cfg.Excel.Path),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"FormName":     opts.Name,
		"OutputPath":   resolvedOutput.Path,
		"Overwrite":    strconv.FormatBool(opts.Overwrite),
		"Initializer":  opts.Initializer,
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}, nil
}

func buildFormWriteScriptArgs(root string, cfg config.Config, opts FormWriteOptions) (map[string]string, error) {
	action := strings.ToLower(strings.TrimSpace(opts.Action))
	if action != "build" && action != "apply" {
		return nil, formWriteArgError{
			code:     "form_build_args_invalid",
			message:  fmt.Sprintf("unsupported form action %q", opts.Action),
			exitCode: output.ExitConfig,
		}
	}
	if err := forms.ValidateFormSpecForAuthoring(forms.SpecInput{DisplayPath: opts.SpecPath}, opts.Spec); err != nil {
		return nil, formWriteArgError{
			code:     formWriteArgsCode(action),
			message:  err.Error(),
			exitCode: output.ExitValidation,
		}
	}
	specJSON, err := json.Marshal(opts.Spec)
	if err != nil {
		return nil, formWriteArgError{
			code:     formWriteArgsCode(action),
			message:  fmt.Sprintf("failed to serialize form spec: %v", err),
			exitCode: output.ExitConfig,
		}
	}
	return map[string]string{
		"Action":                  action,
		"Phase":                   "import",
		"WorkbookPath":            workbookPath(root, cfg.Excel.Path),
		"FormsDir":                filepath.Join(root, cfg.Src.Forms),
		"CodeSource":              cfg.UserForm.CodeSource,
		"Folders":                 strconv.FormatBool(cfg.VBA.Folders),
		"FolderAnnotation":        cfg.VBA.FolderAnnotation,
		"DefaultComponentFolders": strconv.FormatBool(cfg.VBA.DefaultComponentFolders),
		"Visible":                 strconv.FormatBool(cfg.Excel.Visible),
		"SpecPath":                opts.SpecPath,
		"SpecJson64":              base64.StdEncoding.EncodeToString(specJSON),
		"Overwrite":               strconv.FormatBool(opts.Overwrite),
		"NoSave":                  strconv.FormatBool(opts.NoSave),
		"UseSession":              strconv.FormatBool(opts.Session),
		"MetadataPath":            filepath.Join(root, ".xlflow", "session.json"),
	}, nil
}

func formWriteArgsCode(action string) string {
	if action == "apply" {
		return "form_apply_args_invalid"
	}
	return "form_build_args_invalid"
}

func resolveFormExportImageOutput(root string, opts FormExportImageOptions) (formExportImageResolvedOutput, error) {
	if strings.TrimSpace(opts.OutPath) == "" {
		return formExportImageResolvedOutput{}, formExportImageArgError{
			code:     "form_export_image_args_invalid",
			message:  "output path is required",
			exitCode: output.ExitConfig,
		}
	}
	trimmed := strings.TrimSpace(opts.OutPath)
	if filepath.Ext(trimmed) == "" {
		return formExportImageResolvedOutput{}, formExportImageArgError{
			code:     "unsupported_image_format",
			message:  `unsupported image format ""; supported formats: png`,
			exitCode: output.ExitValidation,
		}
	}
	path, format, err := normalizeExportImagePath(root, opts.OutPath, "png")
	if err != nil {
		var exportErr exportImageArgError
		if errors.As(err, &exportErr) {
			return formExportImageResolvedOutput{}, formExportImageArgError(exportErr)
		}
		return formExportImageResolvedOutput{}, err
	}
	if format != "png" {
		return formExportImageResolvedOutput{}, formExportImageArgError{
			code:     "unsupported_image_format",
			message:  fmt.Sprintf("unsupported image format %q; supported formats: png", format),
			exitCode: output.ExitValidation,
		}
	}
	return formExportImageResolvedOutput{Path: path}, nil
}

func (r Runner) UIButtonAdd(cfg config.Config, opts UIButtonAddOptions, cmdOpts ...CommandOptions) (output.Envelope, int, error) {
	return r.run("ui", buildUIButtonAddScriptArgs(r.RootDir, cfg, opts), cmdOpts...)
}

func buildUIButtonAddScriptArgs(root string, cfg config.Config, opts UIButtonAddOptions) map[string]string {
	return map[string]string{
		"Action":       "add",
		"WorkbookPath": workbookPath(root, cfg.Excel.Path),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":        opts.Sheet,
		"Cell":         opts.Cell,
		"Text":         opts.Text,
		"Macro":        opts.Macro,
		"Id":           opts.ID,
		"Width":        strconv.Itoa(opts.Width),
		"Height":       strconv.Itoa(opts.Height),
		"CreateSheet":  strconv.FormatBool(opts.CreateSheet),
		"VerifyMacro":  strconv.FormatBool(opts.VerifyMacro),
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
}

func (r Runner) UIButtonList(cfg config.Config, opts UIButtonListOptions, cmdOpts ...CommandOptions) (output.Envelope, int, error) {
	return r.run("ui", buildUIButtonListScriptArgs(r.RootDir, cfg, opts), cmdOpts...)
}

func buildUIButtonListScriptArgs(root string, cfg config.Config, opts UIButtonListOptions) map[string]string {
	return map[string]string{
		"Action":       "list",
		"WorkbookPath": workbookPath(root, cfg.Excel.Path),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":        opts.Sheet,
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
}

func (r Runner) UIButtonRemove(cfg config.Config, opts UIButtonRemoveOptions, cmdOpts ...CommandOptions) (output.Envelope, int, error) {
	return r.run("ui", buildUIButtonRemoveScriptArgs(r.RootDir, cfg, opts), cmdOpts...)
}

func (r Runner) ExportImage(cfg config.Config, opts ExportImageOptions) (output.Envelope, int, error) {
	scriptArgs, err := buildExportImageScriptArgs(r.RootDir, cfg, opts)
	if err != nil {
		code, exitCode := exportImageArgFailure(err)
		return output.Failure("export-image", output.Error{Code: code, Message: err.Error(), Source: "xlflow"}), exitCode, nil
	}
	return r.run("export-image", scriptArgs, opts.Keepalive)
}

func (r Runner) ProcessList(opts ProcessListOptions) (output.Envelope, int, error) {
	action := strings.TrimSpace(opts.Action)
	if action == "" {
		action = "list"
	}
	args := map[string]string{"Action": action}
	pids, recoveryErr := r.recoveryProbePIDs()
	if recoveryErr != nil {
		failure := newCoordinationSetupFailure("process list", coordination.RecoveryCheckFailedCode, recoveryErr)
		return failure.env, failure.exitCode, nil
	}
	if len(pids) > 0 {
		if body, marshalErr := json.Marshal(pids); marshalErr == nil {
			args["SkipWorkbookProbePids"] = string(body)
		}
	}
	env, code, err := r.run("process", args)
	env.Command = "process list"
	return env, code, err
}

func (r Runner) ProcessCleanup(opts ProcessCleanupOptions) (resultEnv output.Envelope, resultCode int, resultErr error) {
	action := strings.TrimSpace(opts.Action)
	if action == "" {
		action = "cleanup"
	}
	args := map[string]string{
		"Action": action,
		"Auto":   strconv.FormatBool(opts.Auto),
		"All":    strconv.FormatBool(opts.All),
	}
	if opts.PID > 0 {
		args["TargetPid"] = strconv.Itoa(opts.PID)
	}
	// Keep the manager until terminal rendering even when every recovery entry
	// changed generation and its temporary lease was released during admission.
	if runtime.GOOS == "windows" && r.Coordination == nil {
		manager, err := r.recoveryManager()
		if err != nil {
			failure := newCoordinationSetupFailure("process cleanup", "coordination_init_failed", err)
			return failure.env, failure.exitCode, nil
		}
		r.Coordination = manager
	}
	defer func() { appendCleanupWarnings(&resultEnv, r.Coordination.DrainCleanupWarnings()) }()
	leases, failure := r.acquireProcessRecoveryLeases(opts)
	if failure != nil {
		failure.env.Command = "process cleanup"
		return failure.env, failure.exitCode, nil
	}
	defer func() {
		releaseRecoveryLeases(leases)
		for _, held := range leases {
			appendCleanupWarnings(&resultEnv, held.lease.DrainCleanupWarnings())
		}
	}()
	env, code, err := r.run("process", args)
	env.Command = "process cleanup"
	clearRecoveredProcessMarkers(&env, opts, leases)
	return env, code, err
}

func (r Runner) EditCell(cfg config.Config, opts EditCellOptions) (output.Envelope, int, error) {
	scriptArgs, err := buildEditCellScriptArgs(r.RootDir, cfg, opts)
	if err != nil {
		code, exitCode := editArgFailure(err)
		return output.Failure("edit", output.Error{Code: code, Message: err.Error(), Source: "xlflow"}), exitCode, nil
	}
	return r.run("edit", scriptArgs, opts.Keepalive)
}

func (r Runner) EditRange(cfg config.Config, opts EditRangeOptions) (output.Envelope, int, error) {
	scriptArgs, err := buildEditRangeScriptArgs(r.RootDir, cfg, opts)
	if err != nil {
		code, exitCode := editArgFailure(err)
		return output.Failure("edit", output.Error{Code: code, Message: err.Error(), Source: "xlflow"}), exitCode, nil
	}
	return r.run("edit", scriptArgs, opts.Keepalive)
}

func (r Runner) EditFormula(cfg config.Config, opts EditFormulaOptions) (output.Envelope, int, error) {
	scriptArgs, err := buildEditFormulaScriptArgs(r.RootDir, cfg, opts)
	if err != nil {
		code, exitCode := editArgFailure(err)
		return output.Failure("edit", output.Error{Code: code, Message: err.Error(), Source: "xlflow"}), exitCode, nil
	}
	return r.run("edit", scriptArgs, opts.Keepalive)
}

func (r Runner) EditRows(cfg config.Config, opts EditRowsOptions) (output.Envelope, int, error) {
	return r.run("edit", buildEditRowsScriptArgs(r.RootDir, cfg, opts), opts.Keepalive)
}

func (r Runner) EditColumns(cfg config.Config, opts EditColumnsOptions) (output.Envelope, int, error) {
	return r.run("edit", buildEditColumnsScriptArgs(r.RootDir, cfg, opts), opts.Keepalive)
}

func (r Runner) EditSheetAdd(cfg config.Config, opts EditSheetAddOptions) (output.Envelope, int, error) {
	return r.run("edit", buildEditSheetAddScriptArgs(r.RootDir, cfg, opts), opts.Keepalive)
}

func buildUIButtonRemoveScriptArgs(root string, cfg config.Config, opts UIButtonRemoveOptions) map[string]string {
	return map[string]string{
		"Action":       "remove",
		"WorkbookPath": workbookPath(root, cfg.Excel.Path),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":        opts.Sheet,
		"Id":           opts.ID,
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
}

func buildEditCellScriptArgs(root string, cfg config.Config, opts EditCellOptions) (map[string]string, error) {
	mutations := 0
	if opts.Value != nil {
		mutations++
	}
	if opts.Formula != nil {
		mutations++
	}
	if opts.Fill != "" {
		mutations++
	}
	if mutations != 1 {
		return nil, editArgError{message: "exactly one of value, formula, or fill is required"}
	}
	args := map[string]string{
		"Action":       "cell",
		"WorkbookPath": workbookPath(root, chooseEditWorkbook(cfg, opts.WorkbookPath)),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":        opts.Sheet,
		"Cell":         opts.Cell,
		"Events":       string(opts.Events),
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
	if opts.Value != nil {
		args["Value"] = *opts.Value
	}
	if opts.Formula != nil {
		args["Formula"] = *opts.Formula
	}
	if opts.Fill != "" {
		args["Fill"] = opts.Fill
	}
	return args, nil
}

func buildEditRangeScriptArgs(root string, cfg config.Config, opts EditRangeOptions) (map[string]string, error) {
	if opts.Fill != "" && opts.Clear != "" {
		return nil, editArgError{message: "fill and clear cannot be combined"}
	}
	args := map[string]string{
		"Action":       "range",
		"WorkbookPath": workbookPath(root, chooseEditWorkbook(cfg, opts.WorkbookPath)),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":        opts.Sheet,
		"RangeAddress": opts.Range,
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
	if opts.Fill != "" {
		args["Fill"] = opts.Fill
	}
	if opts.Clear != "" {
		args["Clear"] = opts.Clear
	}
	return args, nil
}

func buildEditFormulaScriptArgs(root string, cfg config.Config, opts EditFormulaOptions) (map[string]string, error) {
	mutations := 0
	if opts.Formula != nil {
		mutations++
	}
	if opts.FormulaR1C1 != nil {
		mutations++
	}
	if mutations != 1 {
		return nil, editArgError{message: "exactly one of formula or formula-r1c1 is required"}
	}
	args := map[string]string{
		"Action":       "formula",
		"WorkbookPath": workbookPath(root, chooseEditWorkbook(cfg, opts.WorkbookPath)),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":        opts.Sheet,
		"RangeAddress": opts.Range,
		"Events":       string(opts.Events),
		"Calculate":    strconv.FormatBool(opts.Calculate),
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
	if opts.Formula != nil {
		args["Formula"] = *opts.Formula
	}
	if opts.FormulaR1C1 != nil {
		args["FormulaR1C1"] = *opts.FormulaR1C1
	}
	return args, nil
}

func buildEditRowsScriptArgs(root string, cfg config.Config, opts EditRowsOptions) map[string]string {
	return map[string]string{
		"Action":       "rows",
		"WorkbookPath": workbookPath(root, chooseEditWorkbook(cfg, opts.WorkbookPath)),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":        opts.Sheet,
		"Rows":         opts.Rows,
		"Height":       strconv.FormatFloat(opts.Height, 'f', -1, 64),
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
}

func buildEditColumnsScriptArgs(root string, cfg config.Config, opts EditColumnsOptions) map[string]string {
	return map[string]string{
		"Action":       "columns",
		"WorkbookPath": workbookPath(root, chooseEditWorkbook(cfg, opts.WorkbookPath)),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":        opts.Sheet,
		"Columns":      opts.Columns,
		"Width":        strconv.FormatFloat(opts.Width, 'f', -1, 64),
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
}

func buildEditSheetAddScriptArgs(root string, cfg config.Config, opts EditSheetAddOptions) map[string]string {
	args := map[string]string{
		"Action":       "sheet_add",
		"WorkbookPath": workbookPath(root, chooseEditWorkbook(cfg, opts.WorkbookPath)),
		"Visible":      strconv.FormatBool(cfg.Excel.Visible),
		"Name":         opts.Name,
		"IfMissing":    strconv.FormatBool(opts.IfMissing),
		"UseSession":   strconv.FormatBool(opts.Session),
		"MetadataPath": filepath.Join(root, ".xlflow", "session.json"),
	}
	if opts.Before != "" {
		args["Before"] = opts.Before
	}
	if opts.After != "" {
		args["After"] = opts.After
	}
	return args
}

func chooseEditWorkbook(cfg config.Config, workbook string) string {
	if workbook != "" {
		return workbook
	}
	return cfg.Excel.Path
}

type exportImageResolvedOutput struct {
	Path    string
	Format  string
	Default bool
}

type exportImageArgError struct {
	code     string
	message  string
	exitCode int
}

func (e exportImageArgError) Error() string {
	return e.message
}

func exportImageArgFailure(err error) (string, int) {
	var argErr exportImageArgError
	if errors.As(err, &argErr) {
		return argErr.code, argErr.exitCode
	}
	return "export_image_args_invalid", output.ExitConfig
}

type editArgError struct {
	message string
}

func (e editArgError) Error() string {
	return e.message
}

func editArgFailure(err error) (string, int) {
	var argErr editArgError
	if errors.As(err, &argErr) {
		return "edit_args_invalid", output.ExitConfig
	}
	return "edit_args_invalid", output.ExitConfig
}

func buildExportImageScriptArgs(root string, cfg config.Config, opts ExportImageOptions) (map[string]string, error) {
	workbook := cfg.Excel.Path
	if opts.WorkbookPath != "" {
		workbook = opts.WorkbookPath
	}
	outputPath, err := resolveExportImageOutput(root, workbook, opts)
	if err != nil {
		return nil, err
	}
	return map[string]string{
		"WorkbookPath":    workbookPath(root, workbook),
		"Visible":         strconv.FormatBool(cfg.Excel.Visible),
		"Sheet":           opts.Sheet,
		"RangeAddress":    opts.Range,
		"OutputPath":      outputPath.Path,
		"OutputIsDefault": strconv.FormatBool(outputPath.Default),
		"ImageFormat":     outputPath.Format,
		"Overwrite":       strconv.FormatBool(opts.Overwrite),
		"UseSession":      strconv.FormatBool(opts.Session),
		"MetadataPath":    filepath.Join(root, ".xlflow", "session.json"),
	}, nil
}

func resolveExportImageOutput(root, workbook string, opts ExportImageOptions) (exportImageResolvedOutput, error) {
	format, err := normalizeExportImageFormat(opts.Format)
	if err != nil {
		return exportImageResolvedOutput{}, err
	}
	if opts.OutPath != "" {
		if opts.OutputDir != "" || opts.Name != "" {
			return exportImageResolvedOutput{}, fmt.Errorf("--out cannot be combined with --output-dir or --name")
		}
		path, format, err := normalizeExportImagePath(root, opts.OutPath, format)
		if err != nil {
			return exportImageResolvedOutput{}, err
		}
		return exportImageResolvedOutput{Path: path, Format: format, Default: false}, nil
	}

	dir := opts.OutputDir
	if dir == "" {
		dir = filepath.Join(".xlflow", "artifacts", "images", sanitizeExportImageComponent(strings.TrimSuffix(filepath.Base(workbook), filepath.Ext(workbook)), "workbook"))
	}
	filename := opts.Name
	if filename == "" {
		filename = defaultExportImageFilename(opts.Sheet, opts.Range, format)
	}
	path, format, err := normalizeExportImagePath(root, filepath.Join(dir, filename), format)
	if err != nil {
		return exportImageResolvedOutput{}, err
	}
	return exportImageResolvedOutput{
		Path:    path,
		Format:  format,
		Default: opts.OutputDir == "" && opts.Name == "",
	}, nil
}

func normalizeExportImageFormat(format string) (string, error) {
	switch strings.ToLower(strings.TrimSpace(format)) {
	case "", "png":
		return "png", nil
	default:
		return "", exportImageArgError{
			code:     "unsupported_image_format",
			message:  fmt.Sprintf("unsupported image format %q; supported formats: png", format),
			exitCode: output.ExitValidation,
		}
	}
}

func normalizeExportImagePath(root, path, format string) (string, string, error) {
	if strings.TrimSpace(path) == "" {
		return "", "", fmt.Errorf("output path is required")
	}
	resolved := path
	if !filepath.IsAbs(resolved) {
		resolved = filepath.Join(root, resolved)
	}
	ext := strings.ToLower(filepath.Ext(resolved))
	switch ext {
	case "":
		resolved += "." + format
	case ".png":
		format = "png"
	default:
		return "", "", exportImageArgError{
			code:     "unsupported_image_format",
			message:  fmt.Sprintf("unsupported image format %q; supported formats: png", strings.TrimPrefix(ext, ".")),
			exitCode: output.ExitValidation,
		}
	}
	return filepath.Clean(resolved), format, nil
}

func defaultExportImageFilename(sheet, cellRange, format string) string {
	name := sanitizeExportImageComponent(sheet, "sheet")
	rangeName := sanitizeExportImageComponent(strings.ReplaceAll(cellRange, ":", "-"), "range")
	return fmt.Sprintf("%s_%s_%s.%s", name, rangeName, time.Now().Format("20060102-150405"), format)
}

func sanitizeExportImageComponent(value, fallback string) string {
	trimmed := strings.TrimSpace(value)
	if trimmed == "" {
		return fallback
	}
	var b strings.Builder
	lastUnderscore := false
	for _, r := range trimmed {
		switch {
		case r == ':' || r == '-' || r == '_':
			if b.Len() > 0 && !lastUnderscore {
				b.WriteRune(r)
				lastUnderscore = r == '_'
			}
		case unicode.IsSpace(r):
			if b.Len() > 0 && !lastUnderscore {
				b.WriteByte('_')
				lastUnderscore = true
			}
		case strings.ContainsRune(`\/:*?"<>|`, r):
			if b.Len() > 0 && !lastUnderscore {
				b.WriteByte('_')
				lastUnderscore = true
			}
		default:
			b.WriteRune(r)
			lastUnderscore = false
		}
	}
	out := strings.Trim(b.String(), "._- ")
	if out == "" {
		return fallback
	}
	return out
}

func (r Runner) run(commandName string, args map[string]string, opts ...CommandOptions) (output.Envelope, int, error) {
	runOpts := commandRunOptions{}
	if len(opts) > 0 {
		runOpts.Keepalive = opts[0]
	}
	return r.runWithOptions(commandName, args, runOpts)
}

type commandRunOptions struct {
	Timeout     time.Duration
	Keepalive   CommandOptions
	Coordinated bool
	Lease       *coordination.Lease
}

func (r Runner) beginBridgeTransaction(commandName string, args map[string]string) (*coordination.Lease, bool, *coordinationFailure) {
	descriptor, err := coordination.LookupBridge(commandName, args)
	if err != nil {
		return nil, false, &coordinationFailure{
			env: output.Failure(commandName, output.Error{
				Code:    coordination.MissingPolicyCode,
				Message: err.Error(),
				Source:  "xlflow",
				Phase:   "coordination.policy",
			}),
			exitCode: output.ExitEnvironment,
		}
	}
	if observed, ok := r.observeRecoveryBeforeBridge(commandName, args, descriptor); ok {
		return nil, false, observed
	}
	return r.acquireBridgeCoordination(commandName, args, descriptor)
}

func (r Runner) runCoordinatedBridge(commandName string, args map[string]string, keepalive CommandOptions, lease *coordination.Lease) (output.Envelope, int, error) {
	return r.runWithOptions(commandName, args, commandRunOptions{
		Keepalive:   keepalive,
		Coordinated: true,
		Lease:       lease,
	})
}

func (r Runner) runWithOptions(commandName string, args map[string]string, opts commandRunOptions) (resultEnv output.Envelope, resultCode int, resultErr error) {
	publishRecovery := func(env output.Envelope, code int, lease *coordination.Lease, recovery ScriptRecovery) (output.Envelope, int, error) {
		if recovery.Required {
			r.BorrowedLeases.RetainCommon()
		}
		return publishWorkbookRecovery(env, code, lease, recovery)
	}
	if r.HostOS != "" && r.HostOS != "windows" {
		// Keep invalid bridge configuration ahead of host availability errors.
		if _, _, err := excelbridge.ResolveMode(r.BridgeMode, os.Getenv(excelbridge.EnvBridge), r.ConfigBridgeMode); err == nil {
			return output.Failure(commandName, output.Error{Code: "environment", Source: "xlflow", Message: "This command requires Windows Excel; run Windows xlflow directly. From WSL, opt in with --wsl or XLFLOW_WSL=1 from a Windows-mounted project with interop enabled."}), output.ExitEnvironment, nil
		}
	}
	env := output.New(commandName)
	var err error
	descriptor, err := coordination.LookupBridge(commandName, args)
	if err != nil {
		env = output.Failure(commandName, output.Error{
			Code:    coordination.MissingPolicyCode,
			Message: err.Error(),
			Source:  "xlflow",
			Phase:   "coordination.policy",
		})
		return env, output.ExitEnvironment, nil
	}
	lease := opts.Lease
	ownsLease := false
	if !opts.Coordinated {
		if observed, ok := r.observeRecoveryBeforeBridge(commandName, args, descriptor); ok {
			return observed.env, observed.exitCode, nil
		}
		var coordinationFailure *coordinationFailure
		lease, ownsLease, coordinationFailure = r.acquireBridgeCoordination(commandName, args, descriptor)
		if coordinationFailure != nil {
			return coordinationFailure.env, coordinationFailure.exitCode, nil
		}
	}
	if lease != nil && ownsLease {
		defer func() { releaseLeaseInto(lease, &resultEnv) }()
	}
	grants := r.BorrowedLeases.CommonGrants()
	if grant := lease.CommonGrant(); grant != "" {
		grants = append(grants, json.RawMessage(grant))
	}
	if len(grants) != 0 {
		args = cloneStringMap(args)
		body, _ := json.Marshal(grants)
		args["CommonWorkbookLeases"] = string(body)
	}

	var uiSession *uiStreamSession
	var debugSession *debugStreamSession
	if enabled, _ := strconv.ParseBool(strings.TrimSpace(args["UIStreamEnabled"])); enabled {
		uiSession, err = newUIStreamSession(opts.Keepalive.Stderr)
		if err != nil {
			env = output.Failure(commandName, output.Error{Code: "ui_stream_init_failed", Message: err.Error(), Source: "xlflow"})
			return env, output.ExitEnvironment, nil
		}
		args = cloneStringMap(args)
		args["UIStreamPipeName"] = uiSession.PipePath()
	}
	if enabled, _ := strconv.ParseBool(strings.TrimSpace(args["DebugStreamEnabled"])); enabled {
		debugSession, err = newDebugStreamSession(opts.Keepalive.Stderr)
		if err != nil {
			env = output.Failure(commandName, output.Error{Code: "debug_stream_init_failed", Message: err.Error(), Source: "xlflow"})
			if uiEvents, uiStreamErr := closeUIStreamSession(uiSession); len(uiEvents) > 0 || uiStreamErr != nil {
				env.UI = mergeUIResult(nil, uiEvents)
				if uiStreamErr != nil {
					env.Logs = append(env.Logs, "UI stream closed with an error: "+uiStreamErr.Error())
				}
			}
			return env, output.ExitEnvironment, nil
		}
		if uiSession == nil {
			args = cloneStringMap(args)
		}
		args["DebugStreamPipeName"] = debugSession.PipePath()
	}

	mode, _, err := excelbridge.ResolveMode(r.BridgeMode, os.Getenv(excelbridge.EnvBridge), r.ConfigBridgeMode)
	if err != nil {
		env = output.Failure(commandName, output.Error{Code: "bridge_mode_invalid", Message: err.Error(), Source: "xlflow", Phase: "bridge.resolve"})
		if debugResult, debugStreamErr := closeDebugStreamSession(debugSession); debugResult != nil || debugStreamErr != nil {
			env.Debug = mergeDebugResult(nil, debugResult)
			if debugStreamErr != nil {
				env.Logs = append(env.Logs, "Debug stream closed with an error: "+debugStreamErr.Error())
			}
		}
		if uiEvents, uiStreamErr := closeUIStreamSession(uiSession); len(uiEvents) > 0 || uiStreamErr != nil {
			env.UI = mergeUIResult(nil, uiEvents)
			if uiStreamErr != nil {
				env.Logs = append(env.Logs, "UI stream closed with an error: "+uiStreamErr.Error())
			}
		}
		return env, output.ExitConfig, nil
	}
	var ctx context.Context
	var cancel context.CancelFunc
	if opts.Timeout > 0 {
		ctx, cancel = context.WithTimeout(context.Background(), opts.Timeout)
	} else {
		ctx, cancel = context.WithCancel(context.Background())
	}
	defer cancel()

	var execution providerExecution
	switch mode {
	case excelbridge.ModeAuto:
		execution = executeBridgeProvider(ctx, bridgeProviderForMode(r.RootDir, excelbridge.ModeDotNet), commandName, args)
	default:
		execution = executeBridgeProvider(ctx, bridgeProviderForMode(r.RootDir, mode), commandName, args)
	}

	provider := execution.provider
	response := execution.response
	err = execution.execErr
	debugResult, debugStreamErr := closeDebugStreamSession(debugSession)
	uiEvents, uiStreamErr := closeUIStreamSession(uiSession)
	if err != nil {
		if response.TimedOut && commandName == "run" {
			env = output.Failure(commandName, output.Error{
				Code:    "macro_timeout",
				Message: fmt.Sprintf("Macro did not complete within %s. Possible causes: a file picker, MsgBox, UserForm, or long-running loop is still waiting.", opts.Timeout.String()),
				Source:  "xlflow",
				Phase:   "invoke_macro",
			})
			env.Logs = []string{
				"Excel automation timed out while running the macro.",
				"Use xlflow run --interactive when a human can complete dialogs, or refactor GUI calls behind a headless entrypoint.",
				"vba_may_still_be_running: the .NET worker was terminated, but Excel may still be executing VBA and COM cleanup was skipped.",
			}
			env.Macro = map[string]any{
				"name":        args["MacroName"],
				"arguments":   []any{},
				"duration_ms": opts.Timeout.Milliseconds(),
			}
			env.RunDiagnostic = map[string]any{
				"kind": "timeout",
				"location": map[string]any{
					"macro": args["MacroName"],
				},
				"vba_may_still_be_running": true,
				"worker": map[string]any{
					"completed": false,
					"timed_out": true,
				},
			}
			env.Warnings = []map[string]any{
				{
					"code":    "vba_may_still_be_running",
					"message": "The timed out VBA execution may still be running inside Excel. The workbook/session should be treated as dirty until Excel is reset or the workbook is reopened.",
				},
			}
			sessionRequested, _ := strconv.ParseBool(strings.TrimSpace(args["UseSession"]))
			workbookPath := args["WorkbookPath"]
			env.Workbook = map[string]any{
				"path":       workbookPath,
				"saved":      false,
				"dirty":      true,
				"needs_save": sessionRequested,
				"session":    sessionRequested,
			}
			env.Session = map[string]any{
				"active":               sessionRequested,
				"dirty":                sessionRequested,
				"save_required":        sessionRequested,
				"live_newer_than_disk": sessionRequested,
				"source_of_truth":      map[bool]string{true: "live_workbook", false: "saved_workbook"}[sessionRequested],
				"workbook_path":        workbookPath,
			}
			env.Suggestions = []map[string]any{
				{"code": "check_dialog", "message": "Inspect Excel for an unresolved dialog, form, file picker, or long-running loop."},
				{"code": "use_interactive", "message": "Use xlflow run --interactive when a human must complete workbook UI."},
				{"code": "reset_excel_session", "message": "Treat the workbook/session as dirty and reset Excel before trusting workbook state if the macro may still be running."},
			}
			if debugStreamErr != nil {
				env.Logs = append(env.Logs, "Debug stream closed with an error: "+debugStreamErr.Error())
			}
			env.Debug = mergeDebugResult(nil, debugResult)
			if uiStreamErr != nil {
				env.Logs = append(env.Logs, "UI stream closed with an error: "+uiStreamErr.Error())
			}
			env.UI = mergeUIResult(nil, uiEvents)
			recovery := recoveryFromArgs(args, "vba_may_still_be_running", string(descriptor.ID))
			return publishRecovery(env, output.ExitValidation, lease, recovery)
		}
		code := "script_failed"
		source := provider.Name()
		phase := ""
		message := err.Error()
		if len(response.Stderr) > 0 {
			message = string(response.Stderr)
		}
		var bridgeErr *excelbridge.Error
		if errors.As(err, &bridgeErr) {
			switch bridgeErr.Kind {
			case excelbridge.ErrorUnsupportedHost:
				code = "environment"
				source = "xlflow"
			case excelbridge.ErrorScriptNotFound:
				code = "script_not_found"
				source = "xlflow"
			case excelbridge.ErrorDotNetMissing, excelbridge.ErrorDotNetRuntime:
				code = "bridge_not_available"
				source = "xlflow"
				phase = "bridge.resolve"
			}
		}
		env = output.Failure(commandName, output.Error{Code: code, Message: message, Source: source, Phase: phase})
		if debugStreamErr != nil {
			env.Logs = append(env.Logs, "Debug stream closed with an error: "+debugStreamErr.Error())
		}
		env.Debug = mergeDebugResult(nil, debugResult)
		if uiStreamErr != nil {
			env.Logs = append(env.Logs, "UI stream closed with an error: "+uiStreamErr.Error())
		}
		env.UI = mergeUIResult(nil, uiEvents)
		if lease != nil && !isBridgeSetupError(err) {
			recovery := recoveryFromArgs(args, "bridge_terminated_during_excel_operation", string(descriptor.ID))
			return publishRecovery(env, output.ExitEnvironment, lease, recovery)
		}
		return env, output.ExitEnvironment, nil
	}

	if execution.decodeErr != nil {
		env = output.Failure(commandName, output.Error{Code: "invalid_script_json", Message: fmt.Sprintf("failed to parse script JSON: %v", execution.decodeErr), Source: provider.Name()})
		env.Logs = []string{string(response.Stdout)}
		if uiStreamErr != nil {
			env.Logs = append(env.Logs, "UI stream closed with an error: "+uiStreamErr.Error())
		}
		env.UI = mergeUIResult(nil, uiEvents)
		if lease != nil {
			recovery := recoveryFromArgs(args, "bridge_response_indeterminate", string(descriptor.ID))
			return publishRecovery(env, output.ExitEnvironment, lease, recovery)
		}
		return env, output.ExitEnvironment, nil
	}
	result := *execution.result
	if provider.Name() == string(excelbridge.ModeDotNet) && result.ProtocolVersion != excelbridge.ProtocolVersion {
		env = output.Failure(commandName, output.Error{
			Code:    "bridge_protocol_mismatch",
			Message: fmt.Sprintf(".NET bridge protocol version %d is incompatible with xlflow protocol version %d", result.ProtocolVersion, excelbridge.ProtocolVersion),
			Source:  "xlflow",
			Phase:   "bridge.resolve",
		})
		if debugStreamErr != nil {
			env.Logs = append(env.Logs, "Debug stream closed with an error: "+debugStreamErr.Error())
		}
		env.Debug = mergeDebugResult(nil, debugResult)
		if uiStreamErr != nil {
			env.Logs = append(env.Logs, "UI stream closed with an error: "+uiStreamErr.Error())
		}
		env.UI = mergeUIResult(nil, uiEvents)
		if lease != nil {
			recovery := recoveryFromArgs(args, "bridge_response_indeterminate", string(descriptor.ID))
			return publishRecovery(env, output.ExitEnvironment, lease, recovery)
		}
		return env, output.ExitEnvironment, nil
	}
	if result.Status == "" {
		result.Status = output.StatusOK
	}
	env.Status = result.Status
	env.Command = commandName
	env.Error = result.Error
	env.Logs = []string(result.Logs)
	if env.Logs == nil {
		env.Logs = []string{}
	}
	env.Diagnostics = enrichDoctorDiagnostics(commandName, mode, provider, result.Diagnostics)
	env.Workbook = result.Workbook
	env.Backup = result.Backup
	env.Source = result.Source
	env.Bridge = result.Bridge
	env.Macro = result.Macro
	env.Macros = result.Macros
	env.Forms = result.Forms
	env.Tests = result.Tests
	env.TestRun = result.TestRun
	env.Runtime = result.Runtime
	env.GUIBoundaries = result.GUIBoundaries
	env.Debug = mergeDebugResult(result.Debug, debugResult)
	env.UI = mergeUIResult(result.UI, uiEvents)
	env.Session = result.Session
	env.Runner = result.Runner
	env.Analysis = result.Analysis
	env.Check = result.Check
	env.RunDiagnostic = result.RunDiagnostic
	env.PushDiagnostic = result.PushDiagnostic
	env.Target = result.Target
	env.Output = result.Output
	env.Build = result.Build
	if debugStreamErr != nil {
		env.Logs = append(env.Logs, "Debug stream closed with an error: "+debugStreamErr.Error())
	}
	env.Spec = result.Spec
	env.Edit = result.Edit
	env.Warnings = result.Warnings
	env.Hints = result.Hints
	env.Inspect = result.Inspect
	if result.DefaultEntry != "" {
		env.DefaultEntry = result.DefaultEntry
	}
	if result.Suggestions != nil {
		env.Suggestions = result.Suggestions
	}
	env.Process = result.Process
	env.TypeDB = result.TypeDB
	if result.Recovery != nil {
		env.Recovery = result.Recovery
	}
	if uiStreamErr != nil {
		env.Logs = append(env.Logs, "UI stream closed with an error: "+uiStreamErr.Error())
	}
	if result.Recovery != nil && !result.Recovery.Required && result.Recovery.CleanupConfirmed && lease != nil {
		if clearErr := clearConfirmedWorkbookRecovery(&env, lease, *result.Recovery); clearErr != nil {
			return output.Failure(commandName, output.Error{
				Code:    "workbook_recovery_clear_failed",
				Message: "Excel cleanup was confirmed, but the workbook recovery marker could not be cleared.",
				Source:  "xlflow",
				Phase:   "coordination.recovery",
				Details: map[string]any{"cause": clearErr.Error()},
			}), output.ExitEnvironment, nil
		}
	}
	if result.Recovery != nil && result.Recovery.Required {
		return publishRecovery(env, exitCodeForScriptResult(result), lease, *result.Recovery)
	}
	if result.Status == output.StatusFailed {
		return env, exitCodeForScriptResult(result), nil
	}
	return env, output.ExitSuccess, nil
}

func clearConfirmedWorkbookRecovery(env *output.Envelope, lease *coordination.Lease, recovery ScriptRecovery) error {
	state, err := lease.RecoveryState()
	if err != nil {
		return err
	}
	if !state.Required {
		if env != nil {
			env.Recovery = map[string]any{
				"required":          false,
				"cleared":           false,
				"cleanup_confirmed": true,
				"reason":            recovery.Reason,
			}
		}
		return nil
	}
	expected := ""
	if state.Metadata != nil {
		expected = state.Metadata.Generation
	}
	cleared, err := lease.ClearRecovery(expected)
	if err != nil {
		return err
	}
	if env != nil {
		env.Recovery = map[string]any{
			"required":          false,
			"cleared":           cleared,
			"cleanup_confirmed": true,
			"reason":            recovery.Reason,
		}
	}
	return nil
}

func cloneStringMap(values map[string]string) map[string]string {
	if values == nil {
		return nil
	}
	cloned := make(map[string]string, len(values))
	for k, v := range values {
		cloned[k] = v
	}
	return cloned
}

func isBridgeSetupError(err error) bool {
	var bridgeErr *excelbridge.Error
	if !errors.As(err, &bridgeErr) {
		return false
	}
	switch bridgeErr.Kind {
	case excelbridge.ErrorUnsupportedHost, excelbridge.ErrorScriptNotFound, excelbridge.ErrorDotNetMissing, excelbridge.ErrorDotNetRuntime:
		return true
	default:
		return false
	}
}

func recoveryFromArgs(args map[string]string, reason, operation string) ScriptRecovery {
	recovery := ScriptRecovery{
		Required:  true,
		Reason:    reason,
		Operation: operation,
	}
	requested, _ := strconv.ParseBool(strings.TrimSpace(args["UseSession"]))
	recovery.Session.Active = requested
	if requested {
		recovery.Session.Owner = "managed"
	}
	metadataPath := strings.TrimSpace(args["MetadataPath"])
	workbookPath := strings.TrimSpace(args["WorkbookPath"])
	if metadataPath == "" || workbookPath == "" {
		return recovery
	}
	body, err := os.ReadFile(metadataPath)
	if err != nil {
		return recovery
	}
	var metadata struct {
		PID          int    `json:"pid"`
		WorkbookPath string `json:"workbook_path"`
		Owner        string `json:"owner"`
	}
	if json.Unmarshal(body, &metadata) != nil || !coordination.SamePath(metadata.WorkbookPath, workbookPath) {
		return recovery
	}
	recovery.Session.Active = true
	recovery.Session.Owner = strings.TrimSpace(metadata.Owner)
	if recovery.Session.Owner == "" {
		recovery.Session.Owner = "managed"
	}
	recovery.ExcelPID = metadata.PID
	return recovery
}

func publishWorkbookRecovery(env output.Envelope, exitCode int, lease *coordination.Lease, recovery ScriptRecovery) (output.Envelope, int, error) {
	if !recovery.Required {
		return env, exitCode, nil
	}
	lease.RetainCommon()
	if strings.TrimSpace(recovery.Reason) == "" {
		recovery.Reason = "excel_state_uncertain"
	}
	if strings.TrimSpace(recovery.Operation) == "" {
		recovery.Operation = env.Command
	}
	if lease == nil {
		env.Recovery = map[string]any{
			"required":  true,
			"published": false,
			"reason":    recovery.Reason,
			"operation": recovery.Operation,
		}
		return env, exitCode, nil
	}
	metadata, err := lease.PublishRecovery(coordination.RecoveryPublication{
		Reason:    recovery.Reason,
		Operation: coordination.CommandID(recovery.Operation),
		Session: coordination.RecoverySession{
			Active: recovery.Session.Active,
			Owner:  recovery.Session.Owner,
		},
		ExcelPID:  recovery.ExcelPID,
		WorkerPID: recovery.WorkerPID,
	})
	if err != nil {
		originalError := env.Error
		env = output.Failure(env.Command, output.Error{
			Code:    coordination.WorkbookRecoveryPublicationFailedCode,
			Message: "Excel state became uncertain, but xlflow could not publish the workbook recovery marker. Stop or close the affected Excel instance before doing any further workbook work.",
			Source:  "xlflow",
			Phase:   "coordination.recovery",
			Details: map[string]any{
				"workbook":       lease.Identity().CanonicalPath,
				"reason":         recovery.Reason,
				"operation":      recovery.Operation,
				"original_error": originalError,
				"cause":          err.Error(),
			},
		})
		env.Recovery = map[string]any{
			"required":  true,
			"published": false,
			"reason":    recovery.Reason,
			"operation": recovery.Operation,
		}
		return env, output.ExitEnvironment, nil
	}
	public := map[string]any{
		"required":    true,
		"published":   true,
		"reason":      metadata.Reason,
		"operation":   metadata.Operation,
		"recorded_at": metadata.RecordedAt.UTC().Format(time.RFC3339Nano),
	}
	if metadata.ExcelPID > 0 {
		public["excel_pid"] = metadata.ExcelPID
	}
	if metadata.WorkerPID > 0 {
		public["worker_pid"] = metadata.WorkerPID
	}
	if metadata.Session.Active || (strings.TrimSpace(metadata.Session.Owner) != "" && !strings.EqualFold(metadata.Session.Owner, "none")) {
		public["session"] = map[string]any{"active": metadata.Session.Active, "owner": metadata.Session.Owner}
	}
	env.Recovery = public
	if marker := lease.CommonMarker(); marker != "" {
		public["common_marker"] = marker
		public["recovery_actions"] = coordination.RecoveryActions(coordination.RecoveryState{Required: true, Metadata: metadata, CommonMarker: marker})
	}
	env.Warnings = appendEnvelopeObject(env.Warnings, map[string]any{
		"code":    coordination.WorkbookRecoveryRequiredCode,
		"message": "The workbook was quarantined because Excel/VBA cleanup could not be confirmed. Use an explicit recovery action before retrying workbook commands.",
	})
	return env, exitCode, nil
}

func appendEnvelopeObject(existing any, value map[string]any) any {
	switch items := existing.(type) {
	case nil:
		return []map[string]any{value}
	case []map[string]any:
		return append(items, value)
	case []any:
		return append(items, value)
	default:
		return []any{items, value}
	}
}

func mergeUIResult(existing any, streamed []map[string]any) any {
	if len(streamed) == 0 {
		return existing
	}
	if existing == nil {
		return map[string]any{"events": streamed}
	}
	existingMap, ok := existing.(map[string]any)
	if !ok {
		return map[string]any{"summary": existing, "events": streamed}
	}
	merged := make(map[string]any, len(existingMap)+1)
	for k, v := range existingMap {
		merged[k] = v
	}
	if prior, ok := merged["events"].([]map[string]any); ok {
		merged["events"] = append(prior, streamed...)
		return merged
	}
	if priorAny, ok := merged["events"].([]any); ok {
		mergedEvents := make([]any, 0, len(priorAny)+len(streamed))
		mergedEvents = append(mergedEvents, priorAny...)
		for _, event := range streamed {
			mergedEvents = append(mergedEvents, event)
		}
		merged["events"] = mergedEvents
		return merged
	}
	merged["events"] = streamed
	return merged
}

func mergeDebugResult(existing any, streamed any) any {
	if streamed == nil {
		return existing
	}
	streamedMap, ok := streamed.(map[string]any)
	if !ok {
		return existing
	}
	if existing == nil {
		return streamedMap
	}
	existingMap, ok := existing.(map[string]any)
	if !ok {
		return streamedMap
	}
	merged := make(map[string]any, len(existingMap)+len(streamedMap))
	for k, v := range existingMap {
		merged[k] = v
	}
	prior := debugEventList(existingMap["events"])
	for k, v := range streamedMap {
		merged[k] = v
	}
	additional := debugEventList(streamedMap["events"])
	if len(prior) > 0 || len(additional) > 0 {
		combined := make([]map[string]any, 0, len(prior)+len(additional))
		combined = append(combined, prior...)
		combined = append(combined, additional...)
		merged["events"] = combined
	}
	count := len(debugEventList(merged["events"]))
	if n, ok := numberValueFromAny(existingMap["count"]); ok && int(n) > count {
		count = int(n)
	}
	if n, ok := numberValueFromAny(streamedMap["count"]); ok && int(n) > count {
		count = int(n)
	}
	merged["count"] = count
	if truthyValue(existingMap["truncated"]) || truthyValue(streamedMap["truncated"]) {
		merged["truncated"] = true
	}
	return merged
}

func numberValueFromAny(value any) (float64, bool) {
	switch typed := value.(type) {
	case int:
		return float64(typed), true
	case int32:
		return float64(typed), true
	case int64:
		return float64(typed), true
	case float32:
		return float64(typed), true
	case float64:
		return typed, true
	default:
		return 0, false
	}
}

func truthyValue(value any) bool {
	switch typed := value.(type) {
	case bool:
		return typed
	case string:
		return strings.EqualFold(strings.TrimSpace(typed), "true")
	default:
		return false
	}
}

func debugEventList(value any) []map[string]any {
	switch typed := value.(type) {
	case []map[string]any:
		return typed
	case []any:
		result := make([]map[string]any, 0, len(typed))
		for _, item := range typed {
			if event, ok := item.(map[string]any); ok {
				result = append(result, event)
			}
		}
		return result
	default:
		return nil
	}
}

func closeUIStreamSession(session *uiStreamSession) ([]map[string]any, error) {
	if session == nil {
		return nil, nil
	}
	if err := session.Close(); err != nil {
		return session.Events(), err
	}
	return session.Events(), nil
}

func closeDebugStreamSession(session *debugStreamSession) (any, error) {
	if session == nil {
		return nil, nil
	}
	if err := session.Close(); err != nil {
		return session.Result(), err
	}
	return session.Result(), nil
}

func exitCodeForScriptResult(result ScriptResult) int {
	if result.Error == nil {
		if result.Status != output.StatusFailed {
			return output.ExitSuccess
		}
		return output.ExitEnvironment
	}
	switch result.Error.Code {
	case "macro_failed", "macro_disabled", "macro_not_found", "macro_timeout", "vba_compile_failed", "vba_line_number_safety_failed", "test_failed", "no_tests_found", "test_not_found", "duplicate_test_name", "ambiguous_test_name", "active_workbook_mismatch", "sheet_not_found", "sheet_exists", "button_not_found", "ui_button_args_invalid", "duplicate_module_name", "invalid_range", "invalid_formula", "output_file_exists", "unsupported_image_format", "session_required", "invalid_color", "invalid_sheet_name", "invalid_cell_address", "invalid_row_selector", "invalid_column_selector", "vba_event_error", "form_not_found", "runtime_form_load_failed", "form_initializer_failed", "control_enumeration_failed", "window_not_found", "image_capture_failed":
		return output.ExitValidation
	case "form_already_exists", "unsupported_form_control", "designer_write_failed":
		return output.ExitValidation
	case "process_args_invalid", "process_not_found":
		return output.ExitConfig
	case "process_enumeration_failed", "process_termination_failed", "process_cleanup_failed", "vba_component_remove_failed", "vba_component_import_name_mismatch", "vba_component_replacement_failed", "build_output_busy", "build_output_directory_failed", "build_temporary_artifact_missing", "build_output_replace_failed":
		return output.ExitEnvironment
	case "pull_args_invalid", "push_args_invalid", "run_args_invalid", "session_args_invalid", "runner_args_invalid", "export_image_args_invalid", "edit_args_invalid", "list_args_invalid", "inspect_args_invalid", "inspect_form_args_invalid", "form_export_image_args_invalid", "form_build_args_invalid", "form_apply_args_invalid", "test_args_invalid":
		return output.ExitConfig
	default:
		return output.ExitEnvironment
	}
}

func workbookPath(root, path string) string {
	if filepath.IsAbs(path) {
		return path
	}
	return filepath.Join(root, path)
}
