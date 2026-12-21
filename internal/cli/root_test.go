package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"runtime"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/analyze"
	"github.com/harumiWeb/xlflow/internal/backup"
	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/excel"
	formulaspkg "github.com/harumiWeb/xlflow/internal/formulas"
	"github.com/harumiWeb/xlflow/internal/lint"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/analysisstats"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
	"github.com/harumiWeb/xlflow/internal/vbafmt"
	"github.com/xuri/excelize/v2"
)

func continuedCLILogicalLine(first, middle, last string, continuations int) string {
	var b strings.Builder
	for i := 0; i < continuations; i++ {
		if i == 0 {
			b.WriteString(first)
		} else {
			b.WriteString(middle)
		}
		b.WriteString(" _\n")
	}
	b.WriteString(last)
	return b.String()
}

type stubReleaseChecker struct {
	release latestRelease
	err     error
}

type runOptionsInput struct {
	Macro              string
	Workbook           string
	Args               []string
	MsgBox             []string
	InputBox           []string
	FileDialog         []string
	Save               bool
	SaveAs             string
	Headless           bool
	Interactive        bool
	Direct             bool
	Fast               bool
	Diagnostic         bool
	DiagnosticExplicit bool
	GUICompileErrors   bool
	Session            bool
	Timeout            time.Duration
	CommandOptions     excel.CommandOptions
	UIStream           bool
}

func TestProjectCompileEquivalentLintIssuesUsesRegistryBlockingPolicy(t *testing.T) {
	findings := []analyze.Finding{
		{Code: "VB037", Severity: "error", File: "Main.bas", Line: 4, Column: 3, Message: "Set cannot be used with a scalar."},
		{Code: "VB045", Severity: "error", File: "Main.bas", Line: 5, Column: 3, Message: "Argument count mismatch."},
		{Code: "VBA228", Severity: "error", File: "Main.bas", Line: 6, Column: 3, Message: "ByRef type mismatch."},
	}
	issues := projectCompileEquivalentLintIssues(findings)
	if len(issues) != 2 || issues[0].Code != "VB037" || issues[1].Code != "VB045" {
		t.Fatalf("projected lint issues = %+v", issues)
	}
	blocking := lint.PushBlockingIssues(issues)
	if len(blocking) != 2 || blocking[0].Code != "VB037" || blocking[1].Code != "VB045" {
		t.Fatalf("projected blocking issues = %+v", blocking)
	}
}

func buildRunOptionsForTest(cfg config.Config, in runOptionsInput) (excel.RunOptions, error) {
	if in.Timeout == 0 {
		in.Timeout = 5 * time.Minute
	}
	return buildRunOptionsWithUIStream(
		cfg,
		in.Macro,
		in.Workbook,
		in.Args,
		in.MsgBox,
		in.InputBox,
		in.FileDialog,
		in.Save,
		in.SaveAs,
		in.Headless,
		in.Interactive,
		in.Direct,
		in.Fast,
		in.Diagnostic,
		in.DiagnosticExplicit,
		in.GUICompileErrors,
		in.Session,
		in.Timeout,
		in.CommandOptions,
		in.UIStream,
	)
}

func (s stubReleaseChecker) LatestRelease(ctx context.Context) (latestRelease, error) {
	return s.release, s.err
}

func TestRootCommandIncludesTestCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"test"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "test" {
		t.Fatalf("expected test command, got %#v", cmd)
	}
	if flag := cmd.Flags().Lookup("filter"); flag == nil {
		t.Fatal("expected test command to define --filter")
	}
	if flag := cmd.Flags().Lookup("ui-stream"); flag == nil {
		t.Fatal("expected test command to define --ui-stream")
	}
	if flag := cmd.Flags().Lookup("isolation"); flag == nil {
		t.Fatal("expected test command to define --isolation")
	}
	if flag := cmd.Flags().Lookup("no-save"); flag == nil {
		t.Fatal("expected test command to define --no-save")
	}
	if flag := cmd.Flags().Lookup("fail-fast"); flag == nil {
		t.Fatal("expected test command to define --fail-fast")
	}
	if flag := cmd.Flags().Lookup("max-failures"); flag == nil {
		t.Fatal("expected test command to define --max-failures")
	}
	if flag := cmd.Flags().Lookup("rerun-failed"); flag == nil {
		t.Fatal("expected test command to define --rerun-failed")
	}
}

func TestRootCommandIncludesVersionCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"version"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "version" {
		t.Fatalf("expected version command, got %#v", cmd)
	}
}

func TestTestCommandRejectsUnsupportedSessionIsolationBeforeBridge(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	var stderr bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &stderr}
	root := a.rootCommand()
	root.SetOut(&stdout)
	root.SetErr(&stderr)
	root.SetArgs([]string{"--json", "test", "--session", "--isolation", "test"})

	err := root.Execute()
	if err == nil {
		t.Fatal("test command error = nil, want unsupported isolation error")
	}
	if code := output.ExitCode(err); code != output.ExitConfig {
		t.Fatalf("exit code = %d, want %d", code, output.ExitConfig)
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code string `json:"code"`
		} `json:"error"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse JSON output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "unsupported_test_isolation" {
		t.Fatalf("unexpected output: %+v", got)
	}
}

func TestTestCommandRejectsExecutionControlInvalidArgsBeforeBridge(t *testing.T) {
	useWindowsExcelHostForTest(t)
	tests := []struct {
		name string
		args []string
		code string
	}{
		{
			name: "fail_fast_with_max_failures",
			args: []string{"--json", "test", "--fail-fast", "--max-failures", "1"},
			code: "test_args_invalid",
		},
		{
			name: "zero_max_failures",
			args: []string{"--json", "test", "--max-failures", "0"},
			code: "test_args_invalid",
		},
		{
			name: "negative_rerun_failed",
			args: []string{"--json", "test", "--rerun-failed", "-1"},
			code: "test_args_invalid",
		},
		{
			name: "session_rerun_failed",
			args: []string{"--json", "test", "--session", "--rerun-failed", "1"},
			code: "unsupported_test_rerun",
		},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			dir := t.TempDir()
			if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
				t.Fatal(err)
			}
			var stdout bytes.Buffer
			var stderr bytes.Buffer
			a := &app{cwd: dir, stdout: &stdout, stderr: &stderr}
			root := a.rootCommand()
			root.SetOut(&stdout)
			root.SetErr(&stderr)
			root.SetArgs(tt.args)

			err := root.Execute()
			if err == nil {
				t.Fatal("test command error = nil, want validation error")
			}
			if code := output.ExitCode(err); code != output.ExitConfig {
				t.Fatalf("exit code = %d, want %d", code, output.ExitConfig)
			}

			var got struct {
				Error struct {
					Code string `json:"code"`
				} `json:"error"`
			}
			if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
				t.Fatalf("failed to parse JSON output: %v\n%s", unmarshalErr, stdout.String())
			}
			if got.Error.Code != tt.code {
				t.Fatalf("error code = %q, want %q", got.Error.Code, tt.code)
			}
		})
	}
}

func TestRootCommandIncludesTypeDBCommands(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	for _, args := range [][]string{
		{"type"},
		{"type", "db"},
		{"type", "db", "status"},
		{"type", "db", "init"},
		{"type", "db", "refresh"},
		{"type", "db", "clean"},
	} {
		cmd, _, err := root.Find(args)
		if err != nil {
			t.Fatalf("Find(%v): %v", args, err)
		}
		if cmd == nil || cmd.Name() != args[len(args)-1] {
			t.Fatalf("Find(%v) = %#v", args, cmd)
		}
		if cmd.Name() == "init" || cmd.Name() == "refresh" {
			if flag := cmd.Flags().Lookup("reference-workbook"); flag == nil || flag.DefValue != "" {
				t.Fatalf("%s must expose an opt-in reference workbook", cmd.Name())
			}
		}
	}
}

func TestRootCommandIncludesBridgeFlag(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	flag := root.PersistentFlags().Lookup("bridge")
	if flag == nil {
		t.Fatal("expected persistent --bridge flag")
	}
}

func TestAttachTypeDBDoctorStatusWarnsWhenGeneratedDBMissing(t *testing.T) {
	t.Setenv(typedb.EnvDir, t.TempDir())
	a := &app{}
	env := output.New("doctor")

	a.attachTypeDBDoctorStatus(&env)

	status, ok := env.TypeDB.(typedb.Status)
	if !ok {
		t.Fatalf("type_db = %T, want typedb.Status", env.TypeDB)
	}
	if status.ManifestExists {
		t.Fatalf("manifest_exists = true, want false")
	}
	warnings := anySlice(env.Warnings)
	if len(warnings) != 1 || warnings[0].(map[string]any)["code"] != "type_db_missing" {
		t.Fatalf("warnings = %#v", env.Warnings)
	}
	hints := anySlice(env.Hints)
	if len(hints) != 1 || hints[0].(map[string]any)["code"] != "type_db_init" {
		t.Fatalf("hints = %#v", env.Hints)
	}
}

func TestLoadDoctorConfigFallsBackWhenConfigMissing(t *testing.T) {
	dir := t.TempDir()
	a := &app{cwd: dir}

	result, err := a.loadDoctorConfig(true)
	if err != nil {
		t.Fatal(err)
	}

	if result.Found {
		t.Fatal("Found = true, want false")
	}
	if result.Path != filepath.Join(dir, config.FileName) {
		t.Fatalf("Path = %q", result.Path)
	}
	if result.CheckWorkbook {
		t.Fatal("CheckWorkbook = true, want false without xlflow.toml")
	}
	if result.Config.Excel.Path != config.Default().Excel.Path {
		t.Fatalf("default workbook path = %q", result.Config.Excel.Path)
	}
	if !hasCode(result.Warnings, "project_config_missing") {
		t.Fatalf("warnings = %#v, want project_config_missing", result.Warnings)
	}
	if !hasCode(result.Warnings, "doctor_workbook_skipped") {
		t.Fatalf("warnings = %#v, want doctor_workbook_skipped", result.Warnings)
	}
	if !hasCode(result.Hints, "project_create") || !hasCode(result.Hints, "project_init") {
		t.Fatalf("hints = %#v, want project setup hints", result.Hints)
	}
}

func TestLoadDoctorConfigKeepsWorkbookCheckWhenConfigExists(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.Excel.Path = filepath.ToSlash(filepath.Join("build", "Configured.xlsm"))
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	a := &app{cwd: dir}

	result, err := a.loadDoctorConfig(true)
	if err != nil {
		t.Fatal(err)
	}

	if !result.Found {
		t.Fatal("Found = false, want true")
	}
	if !result.CheckWorkbook {
		t.Fatal("CheckWorkbook = false, want true")
	}
	if result.Config.Excel.Path != cfg.Excel.Path {
		t.Fatalf("Excel.Path = %q, want %q", result.Config.Excel.Path, cfg.Excel.Path)
	}
	if len(result.Warnings) != 0 || len(result.Hints) != 0 {
		t.Fatalf("unexpected fallback messages: warnings=%#v hints=%#v", result.Warnings, result.Hints)
	}
}

func TestLoadDoctorConfigFailsWhenConfigIsInvalid(t *testing.T) {
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte("[excel\npath ="), 0o644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}

	_, err := a.loadDoctorConfig(false)
	if err == nil {
		t.Fatal("expected invalid config error")
	}
	if got := output.ExitCode(err); got != output.ExitConfig {
		t.Fatalf("exit code = %d, want %d", got, output.ExitConfig)
	}
	if !strings.Contains(stdout.String(), "config_error") {
		t.Fatalf("stdout = %q, want config_error", stdout.String())
	}
}

func TestAttachDoctorProjectConfigDiagnosticsPreservesBridgeDiagnostics(t *testing.T) {
	env := output.New("doctor")
	env.Diagnostics = map[string]any{
		"excel": map[string]any{"com_activation": true},
	}
	result := doctorConfigLoadResult{
		Found: false,
		Path:  filepath.Join("C:\\work", config.FileName),
	}

	attachDoctorProjectConfigDiagnostics(&env, result)

	diag := cliObjectMap(env.Diagnostics)
	excel := cliObjectMap(diag["excel"])
	if excel["com_activation"] != true {
		t.Fatalf("excel diagnostics not preserved: %#v", diag)
	}
	projectConfig := cliObjectMap(diag["project_config"])
	if projectConfig["found"] != false || projectConfig["path"] != result.Path {
		t.Fatalf("project_config diagnostics = %#v", projectConfig)
	}
}

func TestAppendVBAObjectModelAccessMessagesFromDoctorDiagnostics(t *testing.T) {
	env := output.New("doctor")
	env.Diagnostics = map[string]any{
		"excel": map[string]any{
			"com_activation":      true,
			"vbide_access":        true,
			"trust_vba_access":    false,
			"automation_security": 1,
		},
	}

	appendVBAObjectModelAccessMessages(&env)

	if !hasCodeFromAny(env.Warnings, vbaObjectModelAccessWarningCode) {
		t.Fatalf("warnings = %#v, want %s", env.Warnings, vbaObjectModelAccessWarningCode)
	}
	if !hasCodeFromAny(env.Hints, "enable_vba_object_model_access") {
		t.Fatalf("hints = %#v, want enable_vba_object_model_access", env.Hints)
	}
}

func TestAppendVBAObjectModelAccessMessagesFromBootstrapFailure(t *testing.T) {
	env := output.Failure("init", output.Error{
		Code:    "vbproject_access_denied",
		Message: "VBProject access is denied. Enable 'Trust access to the VBA project object model' in Excel Trust Center.",
		Phase:   "open_workbook",
	})

	appendVBAObjectModelAccessMessages(&env)
	appendVBAObjectModelAccessMessages(&env)

	warnings := anySlice(env.Warnings)
	if len(warnings) != 1 || cliObjectMap(warnings[0])["code"] != vbaObjectModelAccessWarningCode {
		t.Fatalf("warnings = %#v, want one %s warning", env.Warnings, vbaObjectModelAccessWarningCode)
	}
	if !hasCodeFromAny(env.Hints, "enable_vba_object_model_access") {
		t.Fatalf("hints = %#v, want enable_vba_object_model_access", env.Hints)
	}
}

func TestAppendVBAObjectModelAccessMessagesFromLocalizedPushFailure(t *testing.T) {
	env := output.Failure("push", output.Error{
		Code:    "push_failed",
		Message: "import_vba_components failed: get_vbproject failed: Exception has been thrown by the target of an invocation. (プログラミングによる Visual Basic プロジェクトへのアクセスは信頼性に欠けます)",
		Phase:   "push",
		Source:  "xlflow-excel-bridge",
	})

	appendVBAObjectModelAccessMessages(&env)

	if !hasCodeFromAny(env.Warnings, vbaObjectModelAccessWarningCode) {
		t.Fatalf("warnings = %#v, want %s", env.Warnings, vbaObjectModelAccessWarningCode)
	}
	if !hasCodeFromAny(env.Hints, "enable_vba_object_model_access") {
		t.Fatalf("hints = %#v, want enable_vba_object_model_access", env.Hints)
	}
}

func TestEnsureLSPTypeDBGeneratedSkipsCurrentDatabase(t *testing.T) {
	dir := t.TempDir()
	t.Setenv(typedb.EnvDir, dir)
	generated := filepath.Join(dir, "excel.generated.json")
	if err := os.WriteFile(generated, []byte(`{"schema_version":1}`), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := typedb.WriteManifest(dir, typedb.Manifest{
		GeneratorVersion: "dev",
		Libraries: []typedb.ManifestLibrary{{
			Name:   "Excel",
			LibID:  "{00020813-0000-0000-C000-000000000046}",
			Major:  1,
			Minor:  9,
			LCID:   0,
			Source: "registry",
			Output: "excel.generated.json",
		}},
	}); err != nil {
		t.Fatal(err)
	}
	var stderr bytes.Buffer
	a := &app{stderr: &stderr, buildInfo: BuildInfo{Version: "dev"}}

	a.ensureLSPTypeDBGenerated()

	if stderr.Len() != 0 {
		t.Fatalf("stderr = %q, want no LSP Type DB bootstrap output", stderr.String())
	}
}

func TestBridgeFlagRejectsRemovedPowerShellValue(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "--bridge", "powershell", "process", "list"})

	err := root.Execute()
	if err == nil {
		t.Fatal("expected --bridge powershell to fail")
	}
	if output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("exit code = %d, want %d", output.ExitCode(err), output.ExitConfig)
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("json output should be valid: %v\n%s", decodeErr, stdout.String())
	}
	if env.Error == nil || env.Error.Code != "bridge_mode_invalid" {
		t.Fatalf("unexpected error: %+v", env.Error)
	}
}

func TestLoadConfigAllowsValidBridgeOverrideWhenConfigBridgeIsInvalid(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
bridge = "broken"
`)
	if err := os.WriteFile(filepath.Join(dir, config.FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	a := &app{cwd: dir, bridge: "dotnet"}
	cfg, err := a.loadConfig("fmt")
	if err != nil {
		t.Fatalf("loadConfig returned error: %v", err)
	}
	if cfg.Excel.Bridge != "broken" {
		t.Fatalf("excel.bridge = %q, want broken", cfg.Excel.Bridge)
	}
}

func TestRootCommandIncludesBackupAndRollbackCommands(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	backupCmd, _, err := root.Find([]string{"backup", "list"})
	if err != nil {
		t.Fatal(err)
	}
	if backupCmd == nil || backupCmd.Name() != "list" {
		t.Fatalf("expected backup list command, got %#v", backupCmd)
	}
	pruneCmd, _, err := root.Find([]string{"backup", "prune"})
	if err != nil {
		t.Fatal(err)
	}
	if pruneCmd == nil || pruneCmd.Name() != "prune" {
		t.Fatalf("expected backup prune command, got %#v", pruneCmd)
	}
	for _, name := range []string{"keep-last", "older-than", "max-total-size", "dry-run", "all-workbooks", "include-invalid", "include-legacy"} {
		if pruneCmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected backup prune command to define --%s", name)
		}
	}
	deleteCmd, _, err := root.Find([]string{"backup", "delete"})
	if err != nil {
		t.Fatal(err)
	}
	if deleteCmd == nil || deleteCmd.Name() != "delete" {
		t.Fatalf("expected backup delete command, got %#v", deleteCmd)
	}
	if deleteCmd.Flags().Lookup("backup") == nil {
		t.Fatal("expected backup delete command to define --backup")
	}
	rollbackCmd, _, err := root.Find([]string{"rollback"})
	if err != nil {
		t.Fatal(err)
	}
	if rollbackCmd == nil || rollbackCmd.Name() != "rollback" {
		t.Fatalf("expected rollback command, got %#v", rollbackCmd)
	}
	for _, name := range []string{"latest", "backup"} {
		if rollbackCmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected rollback command to define --%s", name)
		}
	}
}

func TestVersionCommandWritesBuildInfoJSON(t *testing.T) {
	var stdout bytes.Buffer
	a := &app{
		stdout:    &stdout,
		stderr:    &bytes.Buffer{},
		buildInfo: BuildInfo{Version: "1.2.3", Commit: "abc123", Date: "2026-05-02T00:00:00Z"},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "version"})

	if err := root.Execute(); err != nil {
		t.Fatalf("version command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Status  string    `json:"status"`
		Command string    `json:"command"`
		Version BuildInfo `json:"version"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Status != output.StatusOK {
		t.Fatalf("status = %q, want %q", got.Status, output.StatusOK)
	}
	if got.Command != "version" {
		t.Fatalf("command = %q, want version", got.Command)
	}
	if got.Version.Version != "1.2.3" || got.Version.Commit != "abc123" || got.Version.Date != "2026-05-02T00:00:00Z" {
		t.Fatalf("unexpected version payload: %#v", got.Version)
	}
}

func TestVersionCommandUsesDefaultBuildInfo(t *testing.T) {
	var stdout bytes.Buffer
	a := &app{
		stdout:    &stdout,
		stderr:    &bytes.Buffer{},
		buildInfo: BuildInfo{}.withDefaults(),
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "version"})

	if err := root.Execute(); err != nil {
		t.Fatalf("version command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Version BuildInfo `json:"version"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Version.Version != "dev" || got.Version.Commit != "none" || got.Version.Date != "unknown" {
		t.Fatalf("unexpected default version payload: %#v", got.Version)
	}
}

func TestAnalyzerUsesApplicationRootAndConfig(t *testing.T) {
	a := &app{cwd: t.TempDir(), buildInfo: BuildInfo{Version: "1.2.3"}}
	cfg := config.Default()

	got := a.analyzer(cfg, nil)
	if got.RootDir != a.cwd || got.Config.Project.Entry != cfg.Project.Entry {
		t.Fatalf("unexpected analyzer configuration: %+v", got)
	}
}

func TestLSPCheckUsesDefaultConfigWhenProjectConfigIsMissing(t *testing.T) {
	typeDBDir := t.TempDir()
	writeLSPCheckTypeDB(t, typeDBDir)
	t.Setenv(typedb.EnvDir, typeDBDir)
	var stdout bytes.Buffer
	var stderr bytes.Buffer
	a := &app{
		cwd:            t.TempDir(),
		stdout:         &stdout,
		stderr:         &stderr,
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "lsp", "--check"})

	if err := root.Execute(); err != nil {
		t.Fatalf("lsp check error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Status      string         `json:"status"`
		Diagnostics map[string]any `json:"diagnostics"`
		TypeDB      struct {
			Dir            string `json:"dir"`
			ManifestExists bool   `json:"manifest_exists"`
			Stale          bool   `json:"stale"`
		} `json:"type_db"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("json output should be valid: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK {
		t.Fatalf("status = %q, want %q", got.Status, output.StatusOK)
	}
	if got.Diagnostics["server"] != "xlflow-vba-lsp" {
		t.Fatalf("unexpected diagnostics: %+v", got.Diagnostics)
	}
	if got.TypeDB.Dir != typeDBDir || !got.TypeDB.ManifestExists || got.TypeDB.Stale {
		t.Fatalf("LSP check must use its dedicated current TypeDB: %+v", got.TypeDB)
	}
	if strings.Contains(stderr.String(), "attempting best-effort generation") {
		t.Fatalf("current fixture unexpectedly entered TypeDB bootstrap: %s", stderr.String())
	}
}

func TestLSPCheckDedicatedTypeDBPreservesAmbientRuntime(t *testing.T) {
	shared := t.TempDir()
	writeLSPCheckTypeDB(t, shared)
	if err := os.WriteFile(filepath.Join(shared, "shared-marker.bin"), []byte("shared runtime must remain untouched"), 0600); err != nil {
		t.Fatal(err)
	}
	entries, err := os.ReadDir(shared)
	if err != nil {
		t.Fatal(err)
	}
	before := map[string][]byte{}
	for _, entry := range entries {
		body, err := os.ReadFile(filepath.Join(shared, entry.Name()))
		if err != nil {
			t.Fatal(err)
		}
		before[entry.Name()] = body
	}
	t.Setenv(typedb.EnvDir, shared)
	// A current synthetic ambient cache makes even the pre-isolation control
	// safe to execute: no real Excel/COM bootstrap is needed or permitted.
	t.Run("missing config check", TestLSPCheckUsesDefaultConfigWhenProjectConfigIsMissing)
	entries, err = os.ReadDir(shared)
	if err != nil {
		t.Fatal(err)
	}
	if len(entries) != len(before) {
		t.Fatalf("shared runtime file count changed: %d != %d", len(entries), len(before))
	}
	for _, entry := range entries {
		body, err := os.ReadFile(filepath.Join(shared, entry.Name()))
		if err != nil {
			t.Fatal(err)
		}
		if !bytes.Equal(body, before[entry.Name()]) {
			t.Fatalf("shared runtime changed: %s", entry.Name())
		}
	}
}

func TestLSPPerformanceLogFlagIsOptIn(t *testing.T) {
	a := &app{}
	cmd, _, err := a.rootCommand().Find([]string{"lsp"})
	if err != nil {
		t.Fatalf("find lsp command: %v", err)
	}
	flag := cmd.Flags().Lookup("performance-log")
	if flag == nil {
		t.Fatal("lsp --performance-log flag is not registered")
		return
	}
	if flag.DefValue != "false" {
		t.Fatalf("performance-log default = %q, want false", flag.DefValue)
	}
}

func TestAnalyzePerformanceLogFlagIsOptInAndPreservesJSON(t *testing.T) {
	flagApp := &app{}
	cmd, _, err := flagApp.rootCommand().Find([]string{"analyze"})
	if err != nil {
		t.Fatalf("find analyze command: %v", err)
	}
	flag := cmd.Flags().Lookup("performance-log")
	if flag == nil {
		t.Fatal("analyze --performance-log flag is not registered")
		return
	}
	if flag.DefValue != "false" {
		t.Fatalf("performance-log default = %q, want false", flag.DefValue)
	}

	dir := writeCLIWarningAnalyzeProject(t, "")
	run := func(args ...string) (string, string) {
		t.Helper()
		var stdout, stderr bytes.Buffer
		a := &app{
			cwd: dir, stdout: &stdout, stderr: &stderr,
			stdoutTerminal: func() bool { return false },
			stderrTerminal: func() bool { return false },
		}
		root := a.rootCommand()
		root.SetArgs(args)
		if err := root.Execute(); err != nil {
			t.Fatalf("analyze command error = %v, exit = %d", err, output.ExitCode(err))
		}
		return stdout.String(), stderr.String()
	}

	plainJSON, plainStderr := run("--json", "analyze")
	profiledJSON, profiledStderr := run("--json", "analyze", "--performance-log")
	if plainJSON != profiledJSON {
		t.Fatalf("profiling changed JSON output:\nplain: %s\nprofiled: %s", plainJSON, profiledJSON)
	}
	if strings.Contains(plainStderr, `operation="analyze/stage"`) {
		t.Fatalf("performance output emitted without opt-in:\n%s", plainStderr)
	}
	for _, expected := range []string{
		`operation="analyze/stage"`, `stage="source_discovery"`, `stage="parse"`,
		`stage="procedure_ir"`, `stage="cfg"`, `stage="effect_summaries"`,
		`stage="object_procedure_summaries"`, `stage="object_entry_states"`,
		`stage="project_context"`, `stage="typedb_load"`, `stage="project_context_indexes"`,
		`stage="project_symbols"`,
		`stage="project_wide_diagnostics"`, `stage="procedure_local_diagnostics"`,
		`stage="typed_excel_diagnostics"`, `stage="byref_diagnostics"`,
		`stage="compile_equivalent_diagnostics"`,
		`stage="suppression_and_finalize"`, `stage="analyze_total"`,
		`stage="procedure_local/source_scan"`, `stage="procedure_local/runtime"`,
		`stage="procedure_local/dictionary"`, `stage="procedure_local/excel"`,
		`stage="procedure_local/other"`,
		`operation="analyze/counter"`, `counter="file_count"`, `counter="line_count"`,
		`counter="module_declaration_count"`, `counter="procedure_count"`,
		`counter="max_lines_per_file"`, `counter="max_procedures_per_file"`,
		`counter="max_calls_per_file"`, `counter="max_statements_per_procedure"`,
		`counter="max_cfg_blocks_per_procedure"`, `counter="max_cfg_edges_per_procedure"`,
		`counter="skipped_array_runs"`, `counter="skipped_excel_runs"`,
		`counter="skipped_runtime_runs"`, `counter="skipped_dictionary_runs"`,
		`counter="source_line_scans"`, `counter="semantic_kernel_runs"`,
		`counter="analysis_plans"`, `counter="skipped_kernel_runs"`,
	} {
		if !strings.Contains(profiledStderr, expected) {
			t.Fatalf("performance output missing %q:\n%s", expected, profiledStderr)
		}
	}
}

func TestWriteAnalyzePerformanceReportsWorkloadCounters(t *testing.T) {
	recorder := analysisstats.NewRecorder()
	recorder.Record(analysisstats.Stage{Name: "procedure_local_diagnostics", Elapsed: time.Millisecond, Outcome: "ok", ResultCount: 2})
	recorder.Record(analysisstats.Stage{Name: "procedure_local_diagnostics", Elapsed: 2 * time.Millisecond, Outcome: "error", ResultCount: 3})
	recorder.Record(analysisstats.Stage{Name: "procedure_local/source_scan", Elapsed: time.Millisecond, Outcome: "ok", ResultCount: 0})
	recorder.Record(analysisstats.Stage{Name: "procedure_local/runtime", Elapsed: 2 * time.Millisecond, Outcome: "ok", ResultCount: 1})
	recorder.Record(analysisstats.Stage{Name: "suppression_and_finalize", Elapsed: time.Millisecond, Outcome: "ok", ResultCount: 1})
	for _, name := range []string{
		"file_count", "procedure_count", "statement_count", "expression_count",
		"call_site_count", "cfg_block_count", "cfg_edge_count", "project_symbol_count",
	} {
		recorder.AddSum(name, 1)
	}
	for _, name := range []string{
		"max_lines_per_file", "max_procedures_per_file", "max_calls_per_file",
		"max_statements_per_procedure", "max_cfg_blocks_per_procedure", "max_cfg_edges_per_procedure",
	} {
		recorder.AddMax(name, 1)
	}
	for _, name := range []string{
		"runtime_candidate_procedures", "array_candidate_procedures",
		"array_participant_procedures",
		"object_candidate_procedures", "dictionary_candidate_procedures",
		"error_candidate_procedures", "dataflow_candidate_procedures",
		"resource_candidate_procedures", "excel_candidate_procedures",
		"application_state_candidate_procedures", "array_cfg_walks",
		"array_interprocedural_cfg_walks", "array_worklist_revisits",
		"dataflow_cfg_walks", "dictionary_cfg_walks", "error_cfg_walks",
		"resource_cfg_walks", "excel_cfg_walks", "runtime_cfg_walks",
		"source_line_scans", "semantic_kernel_runs",
		"planned_runtime_runs", "skipped_runtime_runs",
		"planned_array_runs", "skipped_array_runs",
		"planned_object_runs", "skipped_object_runs",
		"planned_dictionary_runs", "skipped_dictionary_runs",
		"planned_error_runs", "skipped_error_runs",
		"planned_dataflow_runs", "skipped_dataflow_runs",
		"planned_resource_runs", "skipped_resource_runs",
		"planned_excel_runs", "skipped_excel_runs",
		"planned_application_state_runs", "skipped_application_state_runs",
		"analysis_plans", "planned_kernel_runs", "skipped_kernel_runs", "semantic_results_reused",
	} {
		recorder.AddSum(name, 1)
	}

	var stderr bytes.Buffer
	writeAnalyzePerformance(&stderr, recorder)
	output := stderr.String()
	for _, expected := range []string{
		`stage="procedure_local_diagnostics" elapsed_ms=3.000`,
		`stage="procedure_local/source_scan"`,
		`stage="procedure_local/runtime"`,
		`calls=2 result_count=5 outcome="error"`,
		`stage="suppression_and_finalize"`,
		`counter="file_count"`, `counter="procedure_count"`,
		`counter="max_lines_per_file"`, `counter="max_procedures_per_file"`,
		`counter="max_calls_per_file"`, `counter="max_statements_per_procedure"`,
		`counter="max_cfg_blocks_per_procedure"`, `counter="max_cfg_edges_per_procedure"`,
		`counter="runtime_candidate_procedures"`, `counter="array_candidate_procedures"`,
		`counter="array_participant_procedures"`,
		`counter="object_candidate_procedures"`, `counter="dictionary_candidate_procedures"`,
		`counter="error_candidate_procedures"`, `counter="dataflow_candidate_procedures"`,
		`counter="resource_candidate_procedures"`, `counter="excel_candidate_procedures"`,
		`counter="application_state_candidate_procedures"`,
		`counter="array_cfg_walks"`, `counter="dataflow_cfg_walks"`,
		`counter="array_interprocedural_cfg_walks"`, `counter="array_worklist_revisits"`,
		`counter="dictionary_cfg_walks"`, `counter="error_cfg_walks"`,
		`counter="resource_cfg_walks"`, `counter="excel_cfg_walks"`,
		`counter="runtime_cfg_walks"`, `counter="source_line_scans"`,
		`counter="semantic_kernel_runs"`,
		`counter="planned_runtime_runs"`, `counter="skipped_runtime_runs"`,
		`counter="planned_array_runs"`, `counter="skipped_array_runs"`,
		`counter="planned_object_runs"`, `counter="skipped_object_runs"`,
		`counter="planned_dictionary_runs"`, `counter="skipped_dictionary_runs"`,
		`counter="planned_error_runs"`, `counter="skipped_error_runs"`,
		`counter="planned_dataflow_runs"`, `counter="skipped_dataflow_runs"`,
		`counter="planned_resource_runs"`, `counter="skipped_resource_runs"`,
		`counter="planned_excel_runs"`, `counter="skipped_excel_runs"`,
		`counter="planned_application_state_runs"`, `counter="skipped_application_state_runs"`,
		`counter="analysis_plans"`, `counter="planned_kernel_runs"`,
		`counter="skipped_kernel_runs"`, `counter="semantic_results_reused"`,
	} {
		if !strings.Contains(output, expected) {
			t.Fatalf("performance output missing %q:\n%s", expected, output)
		}
	}
}

func TestLintCommandJSONIncludesConfigWarnings(t *testing.T) {
	dir := writeCLIWarningLintProject(t, `forbid_select = false`)
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "lint"})

	if err := root.Execute(); err != nil {
		t.Fatalf("lint command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if !hasCLIWarning(got.Warnings, "deprecated_lint_rule_config", "VB002") {
		t.Fatalf("expected config deprecation warning, got %+v", got.Warnings)
	}
}

func TestLintCommandReturnsSuccessForWarningOnlyIssues(t *testing.T) {
	dir := writeCLIInlineSuppressionProject(t, "lint", `Option Explicit
Public Sub Run()
  Range("A1").Select
End Sub
`)
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "lint"})

	if err := root.Execute(); err != nil {
		t.Fatalf("lint warning-only command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Status string        `json:"status"`
		Error  *output.Error `json:"error"`
		Issues []lint.Issue  `json:"issues"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Status != output.StatusOK || got.Error != nil {
		t.Fatalf("warning-only lint output = %+v, want status ok without error", got)
	}
	if len(got.Issues) != 1 || got.Issues[0].Code != "VB002" || got.Issues[0].Severity != "warning" {
		t.Fatalf("warning-only lint issues = %+v, want one VB002 warning", got.Issues)
	}
}

func TestCheckCommandReturnsSuccessForWarningOnlyDiagnostics(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := writeCLIInlineSuppressionProject(t, "check", `Option Explicit
Public Sub Run()
  On Error Resume Next
  Debug.Print "one"
  Debug.Print "two"
  On Error GoTo 0
  Range("A1").Select
End Sub
`)
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
		checkDoctor: func(config.Config, excel.CommandOptions) (output.Envelope, int, error) {
			return output.New("doctor"), output.ExitSuccess, nil
		},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "check"})

	if err := root.Execute(); err != nil {
		t.Fatalf("check warning-only command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Status   string            `json:"status"`
		Error    *output.Error     `json:"error"`
		Check    map[string]any    `json:"check"`
		Issues   []lint.Issue      `json:"issues"`
		Analysis []analyze.Finding `json:"analysis"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("decode check JSON: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK || got.Error != nil {
		t.Fatalf("warning-only check output = %+v, want status ok without error", got)
	}
	if bytes.Contains(stdout.Bytes(), []byte(`"analysis_outcome"`)) {
		t.Fatalf("check must omit analysis_outcome\n%s", stdout.String())
	}
	wantCounts := map[string]int{"lint": len(got.Issues), "analyze": len(got.Analysis)}
	for name, wantCount := range wantCounts {
		result, ok := got.Check[name].(map[string]any)
		if !ok {
			t.Fatalf("check[%q] = %#v, want result", name, got.Check[name])
		}
		status, statusOK := result["status"].(string)
		count, countOK := result["count"].(float64)
		if !statusOK || !countOK || status != output.StatusOK || int(count) != wantCount {
			t.Fatalf("check[%q] = %#v, want status ok and count %d", name, result, wantCount)
		}
	}
	if len(got.Issues) != 1 || got.Issues[0].Code != "VB002" || got.Issues[0].Severity != "warning" {
		t.Fatalf("warning-only check issues = %+v, want one VB002 warning", got.Issues)
	}
	if len(got.Analysis) == 0 {
		t.Fatal("warning-only check analysis is empty")
	}
	for _, finding := range got.Analysis {
		if finding.Severity != "warning" && finding.Severity != "information" {
			t.Fatalf("warning-only check analysis contains blocking finding: %+v", finding)
		}
	}
	if !slices.ContainsFunc(got.Analysis, func(finding analyze.Finding) bool {
		return finding.Code == "VBA214" && finding.Severity == "warning"
	}) {
		t.Fatalf("warning-only check analysis = %+v, want VBA214 warning", got.Analysis)
	}
}

func TestLintCommandPlainIncludesConfigWarnings(t *testing.T) {
	dir := writeCLIWarningLintProject(t, `forbid_public_module_fields = true
disabled_rules = ["VB006"]`)
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"lint"})

	if err := root.Execute(); err != nil {
		t.Fatalf("lint command error = %v, exit = %d", err, output.ExitCode(err))
	}
	text := stdout.String()
	for _, want := range []string{"Warnings:", "[lint].forbid_public_module_fields=true is deprecated", "Remove [lint].forbid_public_module_fields", "lint rule VB006 is enabled", "[lint].disabled_rules takes precedence"} {
		if !strings.Contains(text, want) {
			t.Fatalf("expected lint output to contain %q:\n%s", want, text)
		}
	}
}

func TestAnalyzeCommandJSONIncludesConfigWarnings(t *testing.T) {
	dir := writeCLIWarningAnalyzeProject(t, `detect_byref_argument_mismatch = true`)
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "analyze"})

	if err := root.Execute(); err != nil {
		t.Fatalf("analyze command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if !hasCLIWarning(got.Warnings, "deprecated_analyze_rule_config", "VBA206") {
		t.Fatalf("expected analyze config deprecation warning, got %+v", got.Warnings)
	}
}

func TestAnalyzeCommandJSONRedactsVBA223Secrets(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	secret := "cli-hardcoded-secret-value"
	body := "Option Explicit\nPublic Sub Run()\n  Dim password As String\n  password = \"" + secret + "\"\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "analyze"})
	if err := root.Execute(); err != nil {
		t.Fatalf("analyze warning-only command error = %v, exit = %d", err, output.ExitCode(err))
	}
	if strings.Contains(stdout.String(), secret) {
		t.Fatalf("analyze JSON contains the hardcoded secret: %s", stdout.String())
	}
	var got struct {
		Status   string            `json:"status"`
		Error    *output.Error     `json:"error"`
		Analysis []analyze.Finding `json:"analysis"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("decode analyze JSON: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK || got.Error != nil {
		t.Fatalf("warning-only analyze output = %+v, want status ok without error", got)
	}
	if len(got.Analysis) != 1 || got.Analysis[0].Code != "VBA223" || got.Analysis[0].Severity != "warning" {
		t.Fatalf("VBA223 JSON analysis = %+v", got.Analysis)
	}
	if !strings.Contains(stdout.String(), "[REDACTED]") {
		t.Fatalf("analyze JSON does not contain fixed redaction: %s", stdout.String())
	}
}

func TestAnalyzeCommandJSONIncludesVBA214ScopeEndLine(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(`Option Explicit
Public Sub Run()
  On Error Resume Next
  Debug.Print "one"
  Debug.Print "two"
  On Error GoTo 0
End Sub
`), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "analyze"})
	if err := root.Execute(); err != nil {
		t.Fatalf("analyze warning-only command error = %v, exit = %d", err, output.ExitCode(err))
	}
	var got struct {
		Status   string            `json:"status"`
		Error    *output.Error     `json:"error"`
		Analysis []analyze.Finding `json:"analysis"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Status != output.StatusOK || got.Error != nil {
		t.Fatalf("warning-only analyze output = %+v, want status ok without error", got)
	}
	if len(got.Analysis) != 1 || got.Analysis[0].Code != "VBA214" || got.Analysis[0].Severity != "warning" || got.Analysis[0].Line != 3 || got.Analysis[0].ScopeEndLine != 6 {
		t.Fatalf("VBA214 JSON analysis = %+v", got.Analysis)
	}
}

func TestLintCommandJSONIncludesInlineSuppressionWarnings(t *testing.T) {
	dir := writeCLIInlineSuppressionProject(t, "lint", `Option Explicit
Public Sub Run()
  ' xlflow:disable-next-line VB999
  Debug.Print "ok"
End Sub
`)
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "lint"})

	if err := root.Execute(); err != nil {
		t.Fatalf("lint command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if !hasCLIWarning(got.Warnings, "unknown_inline_suppression_rule", "VB999") {
		t.Fatalf("expected inline suppression warning, got %+v", got.Warnings)
	}
}

func TestLintCommandPlainIncludesInlineSuppressionWarnings(t *testing.T) {
	dir := writeCLIInlineSuppressionProject(t, "lint", `Option Explicit
Public Sub Run()
  ' xlflow:disable-next-line VB002
  Debug.Print "ok"
End Sub
`)
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"lint"})

	if err := root.Execute(); err != nil {
		t.Fatalf("lint command error = %v, exit = %d", err, output.ExitCode(err))
	}
	text := stdout.String()
	for _, want := range []string{"Warnings:", "unused_inline_suppression", "VB002"} {
		if !strings.Contains(text, want) {
			t.Fatalf("expected lint output to contain %q:\n%s", want, text)
		}
	}
}

func TestAnalyzeCommandJSONIncludesInlineSuppressionWarnings(t *testing.T) {
	dir := writeCLIInlineSuppressionProject(t, "analyze", `Option Explicit
Public Sub Run()
  ' xlflow:disable-next-line VBA999
  Debug.Print "ok"
End Sub
`)
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "analyze"})

	if err := root.Execute(); err != nil {
		t.Fatalf("analyze command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if !hasCLIWarning(got.Warnings, "unknown_inline_suppression_rule", "VBA999") {
		t.Fatalf("expected inline suppression warning, got %+v", got.Warnings)
	}
}

func TestMergeWarningsUniqueDeduplicatesCheckSuppressionWarnings(t *testing.T) {
	lintWarnings := []map[string]any{
		{"code": "unknown_inline_suppression_rule", "rule": "VB999", "file": "src/modules/Main.bas", "line": 2},
	}
	analyzeWarnings := []map[string]any{
		{"code": "unknown_inline_suppression_rule", "rule": "VB999", "file": "src/modules/Main.bas", "line": 2},
		{"code": "unused_inline_suppression", "rule": "VBA205", "file": "src/modules/Main.bas", "line": 3, "target_line": 4},
	}

	got := mergeWarningsUnique(lintWarnings, analyzeWarnings)
	if len(got) != 2 {
		t.Fatalf("warnings = %+v, want 2 unique entries", got)
	}
}

func writeCLIWarningLintProject(t *testing.T, lintConfig string) string {
	t.Helper()
	dir := t.TempDir()
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte("Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	body := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]
` + lintConfig + "\n"
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	return dir
}

func writeCLIInlineSuppressionProject(t *testing.T, command string, moduleBody string) string {
	t.Helper()
	dir := t.TempDir()
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(strings.ToLower(moduleBody), "attribute vb_name") {
		moduleBody = "Attribute VB_Name = \"Main\"\n" + moduleBody
	}
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(moduleBody), 0o644); err != nil {
		t.Fatal(err)
	}
	body := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]

[analyze]
`
	if command == "lint" {
		body = strings.Replace(body, "\n[analyze]\n", "\n", 1)
	}
	if command == "analyze" {
		body = strings.Replace(body, "\n[lint]\n", "\n", 1)
	}
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	return dir
}

func writeCLIModuleMutationProject(t *testing.T) string {
	t.Helper()
	dir := t.TempDir()
	cfg := config.Default()
	cfg.Excel.Path = filepath.Join("build", "Book.xlsm")
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	return dir
}

func writeCLIModuleFile(t *testing.T, root string, relPath string, body string) {
	t.Helper()
	path := filepath.Join(root, filepath.FromSlash(relPath))
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
}

func writeCLIWarningAnalyzeProject(t *testing.T, analyzeConfig string) string {
	t.Helper()
	dir := t.TempDir()
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte("Option Explicit\nPublic Sub Run()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	body := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
` + analyzeConfig + "\n"
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	return dir
}

func hasCLIWarning(warnings []map[string]any, code string, rule string) bool {
	for _, warning := range warnings {
		if warning["code"] == code && warning["rule"] == rule {
			return true
		}
	}
	return false
}

func hasCode(items []map[string]any, code string) bool {
	for _, item := range items {
		if item["code"] == code {
			return true
		}
	}
	return false
}

func hasCodeFromAny(items any, code string) bool {
	for _, item := range anySlice(items) {
		if cliObjectMap(item)["code"] == code {
			return true
		}
	}
	return false
}

func TestVersionCommandVerboseIncludesExecutableAndFeatures(t *testing.T) {
	var stdout bytes.Buffer
	a := &app{
		stdout:    &stdout,
		stderr:    &bytes.Buffer{},
		buildInfo: BuildInfo{Version: "1.2.3", Commit: "abc123", Date: "2026-05-02T00:00:00Z"},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "version", "--verbose"})

	if err := root.Execute(); err != nil {
		t.Fatalf("version verbose command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Version struct {
			Version        string `json:"version"`
			ExecutablePath string `json:"executable_path"`
			Features       []struct {
				Name string `json:"name"`
			} `json:"features"`
		} `json:"version"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Version.Version != "1.2.3" {
		t.Fatalf("version = %q", got.Version.Version)
	}
	if got.Version.ExecutablePath == "" {
		t.Fatal("expected executable path in verbose version payload")
	}
	if len(got.Version.Features) == 0 {
		t.Fatal("expected supported features in verbose version payload")
	}
}

func TestRootCommandIncludesRunFlags(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"run"})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"arg", "msgbox", "inputbox", "filedialog", "input", "save", "no-save", "save-as", "headless", "interactive", "direct", "fast", "diagnostic", "gui-compile-errors", "session", "timeout", "ui-stream", "push"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected run command to define --%s", name)
		}
	}
}

func TestBuildRunPushOptionsUsesSessionNoSave(t *testing.T) {
	opts, err := buildRunPushOptions(true, false, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if !opts.Session {
		t.Fatalf("Session = false, want true")
	}
	if !opts.NoSave {
		t.Fatalf("NoSave = false, want true for session run --push")
	}
	if opts.BackupMode != "always" {
		t.Fatalf("BackupMode = %q, want always", opts.BackupMode)
	}
}

func TestBuildRunPushOptionsSavesNonSessionPush(t *testing.T) {
	opts, err := buildRunPushOptions(false, false, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Session {
		t.Fatalf("Session = true, want false")
	}
	if opts.NoSave {
		t.Fatalf("NoSave = true, want false for non-session run --push")
	}
	if opts.BackupMode != "always" {
		t.Fatalf("BackupMode = %q, want always", opts.BackupMode)
	}
}

func TestBuildRunPushOptionsPreservesFast(t *testing.T) {
	opts, err := buildRunPushOptions(false, true, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if !opts.Fast {
		t.Fatalf("Fast = false, want true for run --push --fast")
	}
}

func TestShouldAttachRunDiagnosticForInvokeMacroTargetFailures(t *testing.T) {
	for _, code := range []string{"macro_failed", "macro_not_found", "macro_disabled"} {
		env := output.Failure("run", output.Error{Code: code, Message: "failed", Phase: "invoke_macro"})
		if !shouldAttachRunDiagnostic(env) {
			t.Fatalf("should attach diagnostic for %s", code)
		}
	}
	env := output.Failure("run", output.Error{Code: "macro_timeout", Message: "timeout", Phase: "invoke_macro"})
	if shouldAttachRunDiagnostic(env) {
		t.Fatal("should not attach run diagnostic for macro_timeout")
	}
}

func TestRunCommandDiagnosticDefaultsTrue(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"run"})
	if err != nil {
		t.Fatal(err)
	}
	flag := cmd.Flags().Lookup("diagnostic")
	if flag == nil {
		t.Fatal("expected --diagnostic flag")
		return
	}
	if flag.DefValue != "true" {
		t.Fatalf("diagnostic default = %q, want true", flag.DefValue)
	}
}

func TestRunCommandIncludesVerboseFlag(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"run"})
	if err != nil {
		t.Fatal(err)
	}
	flag := cmd.Flags().Lookup("verbose")
	if flag == nil {
		t.Fatal("expected --verbose flag")
		return
	}
	if flag.DefValue != "false" {
		t.Fatalf("verbose default = %q, want false", flag.DefValue)
	}
}

func TestHeadlessGUIBoundaryLogsExplainReachabilityAndLintOverride(t *testing.T) {
	logs := headlessGUIBoundaryLogs(config.Default())
	for _, want := range []string{
		"Headless preflight follows the target macro call graph",
		"Use xlflow run --interactive if a human can operate Excel dialogs.",
		"replace raw MsgBox/InputBox/file dialog calls with XlflowUI wrappers",
		"--msgbox/--inputbox/--filedialog",
		"[lint].forbid_interactive_input = false",
	} {
		found := false
		for _, line := range logs {
			if strings.Contains(line, want) {
				found = true
				break
			}
		}
		if !found {
			t.Fatalf("expected headless GUI boundary log containing %q in %#v", want, logs)
		}
	}

	cfg := config.Default()
	cfg.Lint.ForbidInteractiveInput = false
	logs = headlessGUIBoundaryLogs(cfg)
	for _, line := range logs {
		if strings.Contains(line, "[lint].forbid_interactive_input = false") {
			t.Fatalf("did not expect lint override hint when interactive-input lint is already disabled: %#v", logs)
		}
	}
}

func TestRootCommandIncludesPushFastFlags(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"push"})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"backup", "fast", "changed-only", "session", "no-save"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected push command to define --%s", name)
		}
	}
}

func TestRootCommandIncludesSessionSaveAndRunnerCommands(t *testing.T) {
	a := &app{}
	root := a.rootCommand()
	for _, args := range [][]string{
		{"session", "start"},
		{"session", "status"},
		{"session", "stop"},
		{"save"},
		{"runner", "install"},
		{"runner", "remove"},
		{"runner", "status"},
	} {
		cmd, _, err := root.Find(args)
		if err != nil {
			t.Fatal(err)
		}
		if cmd == nil || cmd.Name() != args[len(args)-1] {
			t.Fatalf("expected command %v, got %#v", args, cmd)
		}
	}
}

func TestRootCommandIncludesInspectGUICommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"inspect-gui"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "inspect-gui" {
		t.Fatalf("expected inspect-gui command, got %#v", cmd)
	}
}

func TestRootCommandIncludesInspectSubcommands(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	for _, args := range [][]string{
		{"inspect", "workbook"},
		{"inspect", "sheets"},
		{"inspect", "form"},
		{"inspect", "range"},
		{"inspect", "used-range"},
		{"inspect", "cell"},
	} {
		cmd, _, err := root.Find(args)
		if err != nil {
			t.Fatal(err)
		}
		if cmd == nil || cmd.Name() != args[len(args)-1] {
			t.Fatalf("expected inspect command %v, got %#v", args, cmd)
		}
	}
}

func TestRootCommandIncludesAttachActiveCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"attach"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "attach" {
		t.Fatalf("expected attach command, got %#v", cmd)
	}
	if cmd.Flags().Lookup("active") == nil {
		t.Fatal("expected attach command to define --active")
	}
}

func TestRootCommandIncludesSessionAttachCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"session", "attach"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "attach" {
		t.Fatalf("expected session attach command, got %#v", cmd)
	}
	if cmd.Flags().Lookup("active") != nil {
		t.Fatal("session attach command must not define --active")
	}
}

func TestRootCommandRejectsRemovedTraceCommand(t *testing.T) {
	a := &app{
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		cwd:            t.TempDir(),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"trace"})
	err := root.Execute()
	if err == nil || !strings.Contains(err.Error(), "unknown command") {
		t.Fatalf("expected unknown command error, got %v", err)
	}
}

func TestExecuteRootUnknownCommandWritesTextErrorToStderr(t *testing.T) {
	var stdout bytes.Buffer
	var stderr bytes.Buffer
	a := &app{
		stdout:         &stdout,
		stderr:         &stderr,
		cwd:            t.TempDir(),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"pussh"})

	err := a.executeRoot(root)
	if err == nil {
		t.Fatal("expected unknown command error")
	}
	if code := output.ExitCode(err); code != output.ExitConfig {
		t.Fatalf("exit code = %d, want %d", code, output.ExitConfig)
	}
	if got := stdout.String(); got != "" {
		t.Fatalf("stdout = %q, want empty", got)
	}
	got := stderr.String()
	for _, want := range []string{
		`Error: unknown command "pussh" for "xlflow"`,
		"Did you mean this?",
		"  push",
		`Run "xlflow --help" for usage.`,
	} {
		if !strings.Contains(got, want) {
			t.Fatalf("stderr missing %q:\n%s", want, got)
		}
	}
}

func TestExecuteRootUnknownCommandWithoutSuggestionOmitsSuggestionBlock(t *testing.T) {
	var stdout bytes.Buffer
	var stderr bytes.Buffer
	a := &app{
		stdout:         &stdout,
		stderr:         &stderr,
		cwd:            t.TempDir(),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"xyznotclose"})

	err := a.executeRoot(root)
	if err == nil {
		t.Fatal("expected unknown command error")
	}
	if code := output.ExitCode(err); code != output.ExitConfig {
		t.Fatalf("exit code = %d, want %d", code, output.ExitConfig)
	}
	if got := stdout.String(); got != "" {
		t.Fatalf("stdout = %q, want empty", got)
	}
	got := stderr.String()
	for _, want := range []string{
		`Error: unknown command "xyznotclose" for "xlflow"`,
		`Run "xlflow --help" for usage.`,
	} {
		if !strings.Contains(got, want) {
			t.Fatalf("stderr missing %q:\n%s", want, got)
		}
	}
	if strings.Contains(got, "Did you mean this?") {
		t.Fatalf("stderr should not include suggestion block:\n%s", got)
	}
}

func TestExecuteRootUnknownCommandJSONWritesStructuredError(t *testing.T) {
	var stdout bytes.Buffer
	var stderr bytes.Buffer
	a := &app{
		stdout:         &stdout,
		stderr:         &stderr,
		cwd:            t.TempDir(),
		rawArgs:        []string{"--json", "pussh"},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "pussh"})

	err := a.executeRoot(root)
	if err == nil {
		t.Fatal("expected unknown command error")
	}
	if code := output.ExitCode(err); code != output.ExitConfig {
		t.Fatalf("exit code = %d, want %d", code, output.ExitConfig)
	}
	if got := stderr.String(); got != "" {
		t.Fatalf("stderr = %q, want empty", got)
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("json output should be valid: %v\n%s", decodeErr, stdout.String())
	}
	if env.Status != output.StatusFailed || env.Command != "xlflow" {
		t.Fatalf("unexpected envelope: %+v", env)
	}
	if env.Error == nil {
		t.Fatal("expected structured error")
	}
	if env.Error.Code != "unknown_command" {
		t.Fatalf("error code = %q, want unknown_command", env.Error.Code)
	}
	if env.Error.Message != `unknown command "pussh"` {
		t.Fatalf("error message = %q", env.Error.Message)
	}
	if !reflect.DeepEqual(env.Error.Suggestions, []string{"push"}) {
		t.Fatalf("suggestions = %#v, want push", env.Error.Suggestions)
	}
}

func TestExecuteRootHelpStillSucceeds(t *testing.T) {
	var stdout bytes.Buffer
	var stderr bytes.Buffer
	a := &app{
		stdout:         &stdout,
		stderr:         &stderr,
		cwd:            t.TempDir(),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetOut(&stdout)
	root.SetErr(&stderr)
	root.SetArgs([]string{"--help"})

	if err := a.executeRoot(root); err != nil {
		t.Fatalf("help returned error: %v", err)
	}
	if !strings.Contains(stdout.String(), "Agent-ready VBA development framework") {
		t.Fatalf("help output missing root summary:\n%s", stdout.String())
	}
	if got := stderr.String(); got != "" {
		t.Fatalf("stderr = %q, want empty", got)
	}
}

func TestRawArgsRequestJSON(t *testing.T) {
	tests := []struct {
		name string
		args []string
		want bool
	}{
		{name: "json before command", args: []string{"--json", "pussh"}, want: true},
		{name: "json true before command", args: []string{"--json=true", "pussh"}, want: true},
		{name: "json false before command", args: []string{"--json=false", "pussh"}, want: false},
		{name: "bridge value before json", args: []string{"--bridge", "dotnet", "--json", "pussh"}, want: true},
		{name: "json after command ignored", args: []string{"pussh", "--json"}, want: false},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			if got := rawArgsRequestJSON(tt.args); got != tt.want {
				t.Fatalf("rawArgsRequestJSON(%v) = %v, want %v", tt.args, got, tt.want)
			}
		})
	}
}

func TestRootCommandIncludesAnalyzeAndCheckCommands(t *testing.T) {
	a := &app{}
	root := a.rootCommand()
	for _, name := range []string{"analyze", "check"} {
		cmd, _, err := root.Find([]string{name})
		if err != nil {
			t.Fatal(err)
		}
		if cmd == nil || cmd.Name() != name {
			t.Fatalf("expected %s command, got %#v", name, cmd)
		}
	}
}

func TestRootCommandIncludesFmtCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"fmt"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "fmt" {
		t.Fatalf("expected fmt command, got %#v", cmd)
	}
	for _, name := range []string{"write", "check", "diff", "stdin", "line-numbers"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected fmt command to define --%s", name)
		}
	}
}

func TestFmtCommandStdinConflictsWithWrite(t *testing.T) {
	a := &app{
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		cwd:            t.TempDir(),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	cmd := a.fmtCommand()
	cmd.SetArgs([]string{"--stdin", "--write"})
	_, err := cmd.ExecuteC()
	if err == nil {
		t.Fatal("expected error for --stdin combined with --write")
	}
	if !strings.Contains(err.Error(), "cannot be combined") {
		t.Fatalf("expected conflict error, got %v", err)
	}
}

func TestFmtCommandModeConflict(t *testing.T) {
	a := &app{
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		cwd:            t.TempDir(),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	cmd := a.fmtCommand()
	cmd.SetArgs([]string{"--write", "--check"})
	_, err := cmd.ExecuteC()
	if err == nil {
		t.Fatal("expected error for --write combined with --check")
	}
	if !strings.Contains(err.Error(), "cannot be combined") {
		t.Fatalf("expected conflict error, got %v", err)
	}
}

func TestFmtCommandStdinConflictsWithLineNumbers(t *testing.T) {
	a := &app{
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		cwd:            t.TempDir(),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	cmd := a.fmtCommand()
	cmd.SetArgs([]string{"--stdin", "--line-numbers", "add"})
	_, err := cmd.ExecuteC()
	if err == nil {
		t.Fatal("expected error for --stdin combined with --line-numbers")
	}
	if !strings.Contains(err.Error(), "--line-numbers") {
		t.Fatalf("expected --line-numbers conflict error, got %v", err)
	}
}

func setupFmtProjectDir(t *testing.T, dir string) {
	t.Helper()
	if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), []byte{}, 0644); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "modules"), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "classes"), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "workbook"), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "tests"), 0755); err != nil {
		t.Fatal(err)
	}
}

func TestFmtWriteViaCLI(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "test.bas")
	original := "Sub Main()\nx=1\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(original), 0644); err != nil {
		t.Fatal(err)
	}
	a := &app{
		cwd:            dir,
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--write", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --write error = %v, exit = %d", err, output.ExitCode(err))
	}
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if string(data) == original {
		t.Fatal("expected file to be written with formatted content")
	}
}

func TestFmtCheckViaCLI(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "test.bas")
	original := "Sub Main()\nx=1\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(original), 0644); err != nil {
		t.Fatal(err)
	}
	a := &app{
		cwd:            dir,
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--check", path})
	err := root.Execute()
	if err == nil {
		t.Fatal("expected non-0 exit for unformatted file with --check")
	}
	if code := output.ExitCode(err); code != output.ExitValidation {
		t.Fatalf("expected exit code %d for --check, got %d", output.ExitValidation, code)
	}
}

func TestFmtFileModeHonorsOperatorSpacingConfig(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), []byte("[fmt]\noperator_spacing = false\n"), 0644); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(dir, "test.bas")
	original := "Sub Main()\nx=1+2\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(original), 0644); err != nil {
		t.Fatal(err)
	}
	a := &app{
		cwd:            dir,
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--write", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --write error = %v, exit = %d", err, output.ExitCode(err))
	}
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(string(data), "    x=1+2") {
		t.Fatalf("expected indentation without operator spacing when disabled:\n%s", string(data))
	}
}

func TestFmtFileModeHonorsDeclarationSpacingConfig(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), []byte("[fmt]\ndeclaration_spacing = false\n"), 0644); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(dir, "test.bas")
	original := "Sub Main()\nDim   x   As   Long\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(original), 0644); err != nil {
		t.Fatal(err)
	}
	a := &app{
		cwd:            dir,
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--write", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --write error = %v, exit = %d", err, output.ExitCode(err))
	}
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(string(data), "    Dim   x   As   Long") {
		t.Fatalf("expected indentation without declaration spacing when disabled:\n%s", string(data))
	}
}

func TestFmtCheckHonorsDeclarationSpacingConfig(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), []byte("[fmt]\ndeclaration_spacing = false\n"), 0644); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(dir, "test.bas")
	input := "Sub Main()\n    Dim   x   As   Long\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(input), 0644); err != nil {
		t.Fatal(err)
	}
	a := &app{
		cwd:            dir,
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--check", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --check should pass when only disabled declaration spacing differs: %v, exit = %d", err, output.ExitCode(err))
	}
}

func TestFmtDiffViaCLI(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "test.bas")
	original := "Sub Main()\nx=1\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(original), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"fmt", "--diff", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --diff error = %v, exit = %d", err, output.ExitCode(err))
	}
	got := stdout.String()
	if !strings.Contains(got, "would be reformatted") {
		t.Fatalf("expected diff summary in output:\n%s", got)
	}
	if !strings.Contains(got, "--- a/") {
		t.Fatalf("expected unified diff old-file header in output:\n%s", got)
	}
	if !strings.Contains(got, "+++ b/") {
		t.Fatalf("expected unified diff new-file header in output:\n%s", got)
	}
	if !strings.Contains(got, "@@") {
		t.Fatalf("expected unified diff hunk header in output:\n%s", got)
	}
	if strings.Contains(got, "- +++ b/") || strings.Contains(got, "- @@") {
		t.Fatalf("diff lines should not be list-prefixed:\n%s", got)
	}
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if string(data) != original {
		t.Fatal("--diff mode should not modify files")
	}
}

func TestFmtJSONEnvelopeViaCLI(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "test.bas")
	formatted := "Sub Main()\n    x = 1\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(formatted), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v\n%s", err, stdout.String())
	}
	if env["command"] != "fmt" {
		t.Fatalf("expected command=fmt, got %v", env["command"])
	}
	outputMap, ok := env["output"].(map[string]any)
	if !ok {
		t.Fatal("expected output map in envelope")
	}
	for _, key := range []string{"mode", "changed", "unchanged", "skipped", "total"} {
		if _, ok := outputMap[key]; !ok {
			t.Fatalf("expected output.%s in JSON envelope", key)
		}
	}
	lineNumbers, ok := outputMap["line_numbers"].(map[string]any)
	if !ok {
		t.Fatal("expected output.line_numbers map in JSON envelope")
	}
	if lineNumbers["mode"] != string(vbafmt.LineNumberModePreserve) {
		t.Fatalf("expected default line-number mode preserve, got %v", lineNumbers["mode"])
	}
	if applied, _ := lineNumbers["applied"].(bool); applied {
		t.Fatalf("expected default inspect line-number payload to report applied=false, got %v", lineNumbers["applied"])
	}
	if changed := outputMap["changed"].(float64); changed != 0 {
		t.Fatalf("expected changed=0 for already formatted file, got %v", changed)
	}
}

func TestFmtLineNumbersJSONViaCLI(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "src", "modules", "Sample.bas")
	input := "Public Sub Sample()\n    Dim x As Integer\n    x = 1 / 0\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(input), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--line-numbers", "add", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --line-numbers add --json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v\n%s", err, stdout.String())
	}
	outputMap, ok := env["output"].(map[string]any)
	if !ok {
		t.Fatal("expected output map in envelope")
	}
	lineNumbers, ok := outputMap["line_numbers"].(map[string]any)
	if !ok {
		t.Fatal("expected output.line_numbers map in envelope")
	}
	if lineNumbers["mode"] != string(vbafmt.LineNumberModeAdd) {
		t.Fatalf("expected mode add, got %v", lineNumbers["mode"])
	}
	if applied, _ := lineNumbers["applied"].(bool); applied {
		t.Fatalf("expected inspect line-number payload to report applied=false, got %v", lineNumbers["applied"])
	}
	if got := lineNumbers["files_to_change"].(float64); got != 1 {
		t.Fatalf("expected files_to_change=1, got %v", got)
	}
	if got := lineNumbers["lines_to_add"].(float64); got != 2 {
		t.Fatalf("expected lines_to_add=2, got %v", got)
	}
}

func TestFmtLineNumbersWriteJSONViaCLI(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "src", "modules", "Sample.bas")
	input := "Public Sub Sample()\n    Dim x As Integer\n    x = 1 / 0\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(input), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--line-numbers", "add", "--write", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --line-numbers add --write --json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v\n%s", err, stdout.String())
	}
	outputMap, ok := env["output"].(map[string]any)
	if !ok {
		t.Fatal("expected output map in envelope")
	}
	lineNumbers, ok := outputMap["line_numbers"].(map[string]any)
	if !ok {
		t.Fatal("expected output.line_numbers map in envelope")
	}
	if applied, _ := lineNumbers["applied"].(bool); !applied {
		t.Fatalf("expected write line-number payload to report applied=true, got %v", lineNumbers["applied"])
	}
	if got := lineNumbers["files_changed"].(float64); got != 1 {
		t.Fatalf("expected files_changed=1, got %v", got)
	}
	if got := lineNumbers["lines_added"].(float64); got != 2 {
		t.Fatalf("expected lines_added=2, got %v", got)
	}
	if _, ok := lineNumbers["lines_to_add"]; ok {
		t.Fatalf("did not expect prospective inspect key lines_to_add in write mode: %#v", lineNumbers)
	}
}

func TestFmtLineNumbersWarningsUsePathInJSONViaCLI(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "src", "modules", "Sample.bas")
	input := "10  ' legacy comment\nPublic Sub Sample()\n    x = 1\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(input), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--line-numbers", "add", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --line-numbers warning --json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v\n%s", err, stdout.String())
	}
	outputMap := env["output"].(map[string]any)
	lineNumbers := outputMap["line_numbers"].(map[string]any)
	warnings, ok := lineNumbers["warnings"].([]any)
	if !ok || len(warnings) == 0 {
		t.Fatalf("expected line_numbers warnings, got %#v", lineNumbers["warnings"])
	}
	warning := warnings[0].(map[string]any)
	if warning["path"] == nil || warning["path"] == "" {
		t.Fatalf("expected warning.path, got %#v", warning)
	}
	if _, exists := warning["file"]; exists {
		t.Fatalf("did not expect warning.file key, got %#v", warning)
	}
}

func TestFmtJSONTargetContractDefaultScope(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	a := &app{
		cwd:            dir,
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt"})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env map[string]any
	if err := json.Unmarshal(a.stdout.(*bytes.Buffer).Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v", err)
	}
	target, ok := env["target"].(map[string]any)
	if !ok {
		t.Fatal("expected target in JSON envelope")
	}
	if target["kind"] != "source" {
		t.Fatalf("expected target.kind=source, got %v", target["kind"])
	}
	path, ok := target["path"].(string)
	if !ok {
		t.Fatal("expected target.path string")
	}
	if !strings.Contains(path, "tests") {
		t.Fatalf("expected default target.path to include tests/, got %q", path)
	}
	if strings.Contains(path, "src") {
		// ok: default scope includes src/*
	} else {
		t.Fatalf("expected default target.path to include src dirs, got %q", path)
	}
}

func TestFmtJSONTargetContractExplicitPath(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "src", "modules", "test.bas")
	formatted := "Sub Main()\n    x = 1\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(formatted), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v", err)
	}
	target, ok := env["target"].(map[string]any)
	if !ok {
		t.Fatal("expected target in JSON envelope")
	}
	if target["kind"] != "source" {
		t.Fatalf("expected target.kind=source, got %v", target["kind"])
	}
	pathStr, ok := target["path"].(string)
	if !ok {
		t.Fatal("expected target.path string")
	}
	if pathStr == "" {
		t.Fatal("expected non-empty target.path for explicit path")
	}
}

func TestFmtStdinViaCLI(t *testing.T) {
	input := "Sub Main()\nx=1\nEnd Sub\n"
	stdinReader, stdinWriter, err := os.Pipe()
	if err != nil {
		t.Fatal(err)
	}
	go func() {
		_, _ = stdinWriter.Write([]byte(input))
		_ = stdinWriter.Close()
	}()
	dir := t.TempDir()
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	oldStdin := os.Stdin
	os.Stdin = stdinReader
	defer func() { os.Stdin = oldStdin }()
	root := a.rootCommand()
	root.SetArgs([]string{"fmt", "--stdin"})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --stdin error = %v, exit = %d", err, output.ExitCode(err))
	}
	got := stdout.String()
	if strings.TrimSpace(got) == "" {
		t.Fatal("expected non-empty formatted output from --stdin")
	}
	if !strings.Contains(got, "x = 1") {
		t.Fatalf("expected stdin fmt to apply default operator spacing:\n%s", got)
	}
}

func TestFmtStdinHonorsOperatorSpacingConfig(t *testing.T) {
	input := "Sub Main()\nx=1+2\nEnd Sub\n"
	stdinReader, stdinWriter, err := os.Pipe()
	if err != nil {
		t.Fatal(err)
	}
	go func() {
		_, _ = stdinWriter.Write([]byte(input))
		_ = stdinWriter.Close()
	}()
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), []byte("[fmt]\noperator_spacing = false\n"), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	oldStdin := os.Stdin
	os.Stdin = stdinReader
	defer func() { os.Stdin = oldStdin }()
	root := a.rootCommand()
	root.SetArgs([]string{"fmt", "--stdin"})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --stdin error = %v, exit = %d", err, output.ExitCode(err))
	}
	got := stdout.String()
	if !strings.Contains(got, "    x=1+2") {
		t.Fatalf("expected stdin fmt to honor disabled operator spacing:\n%s", got)
	}
}

func TestFmtStdinHonorsDeclarationSpacingConfig(t *testing.T) {
	input := "Sub Main()\nDim   x   As   Long\nEnd Sub\n"
	stdinReader, stdinWriter, err := os.Pipe()
	if err != nil {
		t.Fatal(err)
	}
	go func() {
		_, _ = stdinWriter.Write([]byte(input))
		_ = stdinWriter.Close()
	}()
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), []byte("[fmt]\ndeclaration_spacing = false\n"), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	oldStdin := os.Stdin
	os.Stdin = stdinReader
	defer func() { os.Stdin = oldStdin }()
	root := a.rootCommand()
	root.SetArgs([]string{"fmt", "--stdin"})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --stdin error = %v, exit = %d", err, output.ExitCode(err))
	}
	got := stdout.String()
	if !strings.Contains(got, "    Dim   x   As   Long") {
		t.Fatalf("expected stdin fmt to honor disabled declaration spacing:\n%s", got)
	}
}

func TestFmtStdinParseErrorViaCLI(t *testing.T) {
	input := "Public Function Broken(ByVal x As String\nEnd Function\n"
	stdinReader, stdinWriter, err := os.Pipe()
	if err != nil {
		t.Fatal(err)
	}
	go func() {
		_, _ = stdinWriter.Write([]byte(input))
		_ = stdinWriter.Close()
	}()
	dir := t.TempDir()
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	oldStdin := os.Stdin
	os.Stdin = stdinReader
	defer func() { os.Stdin = oldStdin }()
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--stdin"})
	err = root.Execute()
	if err == nil {
		t.Fatal("expected fmt --stdin parse error")
	}
	if output.ExitCode(err) != output.ExitEnvironment {
		t.Fatalf("expected environment exit, got %d for %v", output.ExitCode(err), err)
	}
	var env map[string]any
	if jsonErr := json.Unmarshal(stdout.Bytes(), &env); jsonErr != nil {
		t.Fatalf("json output should be valid: %v\n%s", jsonErr, stdout.String())
	}
	errorMap, ok := env["error"].(map[string]any)
	if !ok {
		t.Fatalf("expected error map, got %#v", env["error"])
	}
	if errorMap["code"] != "fmt_failed" {
		t.Fatalf("expected fmt_failed, got %#v", errorMap)
	}
}

func TestFmtStdinRejectsPathArgsViaCLI(t *testing.T) {
	dir := t.TempDir()
	a := &app{
		cwd:            dir,
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"fmt", "--stdin", "src/modules/Test.bas"})
	err := root.Execute()
	if err == nil {
		t.Fatal("expected error for --stdin combined with path args")
	}
	if !strings.Contains(err.Error(), "path arguments") {
		t.Fatalf("expected path-argument validation error, got %v", err)
	}
}

func TestFmtStdinDetectsClassModuleViaCLI(t *testing.T) {
	input := "VERSION 1.0 CLASS\nBEGIN\nMultiUse = -1\nEND\nAttribute VB_Name = \"Test\"\nOption Explicit\nPublic Sub Run()\nx=1\nEnd Sub\n"
	stdinReader, stdinWriter, err := os.Pipe()
	if err != nil {
		t.Fatal(err)
	}
	go func() {
		_, _ = stdinWriter.Write([]byte(input))
		_ = stdinWriter.Close()
	}()
	dir := t.TempDir()
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	oldStdin := os.Stdin
	os.Stdin = stdinReader
	defer func() { os.Stdin = oldStdin }()
	root := a.rootCommand()
	root.SetArgs([]string{"fmt", "--stdin"})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --stdin error = %v, exit = %d", err, output.ExitCode(err))
	}
	got := stdout.String()
	if !strings.Contains(got, "VERSION 1.0 CLASS") || !strings.Contains(got, `Attribute VB_Name = "Test"`) {
		t.Fatalf("expected class header to be preserved for stdin class input:\n%s", got)
	}
}

func TestFmtJSONWarningsUseSkipReasonViaCLI(t *testing.T) {
	dir := t.TempDir()
	setupFmtProjectDir(t, dir)
	path := filepath.Join(dir, "UserForm1.frm")
	if err := os.WriteFile(path, []byte("VERSION 5.00\n"), 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", path})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v\n%s", err, stdout.String())
	}
	warnings, ok := env["warnings"].([]any)
	if !ok || len(warnings) != 1 {
		t.Fatalf("expected one warning, got %v", env["warnings"])
	}
	warning, ok := warnings[0].(map[string]any)
	if !ok {
		t.Fatalf("expected warning map, got %T", warnings[0])
	}
	if warning["code"] != "unsupported extension: .frm" {
		t.Fatalf("expected warning code to use skip reason, got %v", warning["code"])
	}
}

func TestFmtStdinJSONViaCLI(t *testing.T) {
	input := "Sub Main()\nx=1\nEnd Sub\n"
	stdinReader, stdinWriter, err := os.Pipe()
	if err != nil {
		t.Fatal(err)
	}
	go func() {
		_, _ = stdinWriter.Write([]byte(input))
		_ = stdinWriter.Close()
	}()
	dir := t.TempDir()
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	oldStdin := os.Stdin
	os.Stdin = stdinReader
	defer func() { os.Stdin = oldStdin }()
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt", "--stdin"})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt --stdin --json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env output.Envelope
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("failed to parse JSON output: %v\nraw: %s", err, stdout.String())
	}
	if env.Command != "fmt" {
		t.Fatalf("expected command 'fmt', got %q", env.Command)
	}
	if env.Status != "ok" {
		t.Fatalf("expected status 'ok', got %q", env.Status)
	}
	if env.Output == nil {
		t.Fatal("expected non-nil output field in JSON envelope")
	}
	outMap, ok := env.Output.(map[string]any)
	if !ok {
		t.Fatalf("expected output to be a map, got %T", env.Output)
	}
	if mode, _ := outMap["mode"].(string); mode != "inspect" {
		t.Fatalf("expected mode 'inspect', got %q", mode)
	}
	if changed, _ := outMap["changed"].(float64); changed != 1 {
		t.Fatalf("expected changed=1, got %v", changed)
	}
	if total, _ := outMap["total"].(float64); total != 1 {
		t.Fatalf("expected total=1, got %v", total)
	}
}

func TestFmtDiffCheckModeConflictViaCLI(t *testing.T) {
	dir := t.TempDir()
	a := &app{
		cwd:            dir,
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"fmt", "--diff", "--check"})
	err := root.Execute()
	if err == nil {
		t.Fatal("expected error for --diff combined with --check")
	}
	if !strings.Contains(err.Error(), "cannot be combined") {
		t.Fatalf("expected conflict error, got %v", err)
	}
}

func TestFmtEmptyProjectViaCLI(t *testing.T) {
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), []byte{}, 0644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         new(bytes.Buffer),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "fmt"})
	if err := root.Execute(); err != nil {
		t.Fatalf("fmt in empty project error = %v, exit = %d", err, output.ExitCode(err))
	}
	var env map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v\n%s", err, stdout.String())
	}
	outputMap, ok := env["output"].(map[string]any)
	if !ok {
		t.Fatal("expected output map in envelope for empty project")
	}
	if total, ok := outputMap["total"]; !ok {
		t.Fatal("expected output.total in empty project envelope")
	} else {
		totalFloat, _ := total.(float64)
		if totalFloat != 0 {
			t.Fatalf("expected total=0 for empty project, got %v", total)
		}
	}
}

func TestRootCommandIncludesMacrosCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"macros"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "macros" {
		t.Fatalf("expected macros command, got %#v", cmd)
	}
	if cmd.Flags().Lookup("session") == nil {
		t.Fatal("expected macros command to define --session")
	}
}

func TestRootCommandIncludesSessionFlagsForWorkbookReaders(t *testing.T) {
	a := &app{}
	root := a.rootCommand()
	for _, args := range [][]string{
		{"list", "forms"},
		{"pull"},
		{"export-image"},
		{"inspect", "workbook"},
		{"inspect", "sheets"},
		{"inspect", "range"},
		{"inspect", "used-range"},
		{"inspect", "cell"},
		{"test"},
	} {
		cmd, _, err := root.Find(args)
		if err != nil {
			t.Fatal(err)
		}
		if cmd.Flags().Lookup("session") == nil {
			t.Fatalf("expected %v command to define --session", args)
		}
	}
}

func TestRootCommandIncludesPullFormulasFlag(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"pull"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd.Flags().Lookup("formulas") == nil {
		t.Fatal("expected pull command to define --formulas")
	}
}

func TestFormulasPullRejectsXlsbWithStructuredUnsupportedFormat(t *testing.T) {
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte("[excel]\npath = \"build/Model.xlsb\"\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	stdout := new(bytes.Buffer)
	a := &app{cwd: dir, stdout: stdout, stderr: new(bytes.Buffer), stdoutTerminal: func() bool { return false }}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "formulas", "pull"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("expected config exit, got err=%v exit=%d output=%s", err, output.ExitCode(err), stdout.String())
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("json output should be valid: %v\n%s", decodeErr, stdout.String())
	}
	if env.Error == nil || env.Error.Code != "workbook_format_unsupported" {
		t.Fatalf("error = %+v, want workbook_format_unsupported", env.Error)
	}
	workbook := cliObjectMap(env.Workbook)
	if workbook["format"] != "xlsb" || workbook["capability"] != "formulas pull" {
		t.Fatalf("workbook payload = %+v", workbook)
	}
}

func TestAttachFormulaPullResultAddsOutputSummary(t *testing.T) {
	root := t.TempDir()
	env := output.New("pull")
	result := formulaspkg.Result{
		Manifest: formulaspkg.Manifest{
			Sheets: []formulaspkg.SheetManifest{
				{Name: "Sheet1"},
				{Name: "Sheet2"},
			},
			ParseStatusSummary: formulaspkg.ParseStatusSummary{OK: 2, Partial: 1},
		},
		Names: []formulaspkg.DefinedName{
			{Name: "TaxRate"},
		},
		OutputDir:          filepath.Join(root, "formulas"),
		ManifestPath:       filepath.Join(root, "formulas", "manifest.json"),
		FormulaRegionCount: 3,
	}

	attachFormulaPullResult(&env, result, root)

	outputPayload := cliObjectMap(env.Output)
	formulas := cliObjectMap(outputPayload["formulas"])
	if formulas["dir"] != "formulas" {
		t.Fatalf("dir = %#v", formulas["dir"])
	}
	if formulas["manifest"] != filepath.ToSlash(filepath.Join("formulas", "manifest.json")) {
		t.Fatalf("manifest = %#v", formulas["manifest"])
	}
	if formulas["sheet_count"] != 2 || formulas["formula_region_count"] != 3 || formulas["defined_name_count"] != 1 {
		t.Fatalf("formulas summary = %#v", formulas)
	}
	parseSummary := cliObjectMap(formulas["parse_status_summary"])
	if parseSummary["ok"] != float64(2) || parseSummary["partial"] != float64(1) || parseSummary["failed"] != float64(0) {
		t.Fatalf("parse summary = %#v", parseSummary)
	}
}

func TestAttachFormulaPullErrorPreservesPullEnvelope(t *testing.T) {
	env := output.New("pull")
	env.Logs = []string{"exported VBA source"}

	attachFormulaPullError(&env, errors.New("bad workbook"))

	if env.Status != output.StatusOK || env.Command != "pull" {
		t.Fatalf("env status changed: %#v", env)
	}
	outputPayload := cliObjectMap(env.Output)
	formulasErr := cliObjectMap(outputPayload["formulas_error"])
	if formulasErr["code"] != "pull_formulas_failed" || formulasErr["message"] != "bad workbook" {
		t.Fatalf("formulas_error = %#v", formulasErr)
	}
	warnings := anySlice(env.Warnings)
	if len(warnings) != 1 {
		t.Fatalf("warnings = %#v", env.Warnings)
	}
	warning := cliObjectMap(warnings[0])
	if warning["code"] != "pull_formulas_failed" || !strings.Contains(fmt.Sprint(warning["message"]), "bad workbook") {
		t.Fatalf("warning = %#v", warning)
	}
}

func TestRootCommandIncludesListFormsCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"list", "forms"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "forms" {
		t.Fatalf("expected list forms command, got %#v", cmd)
	}
	for _, name := range []string{"session"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected list forms command to define --%s", name)
		}
	}
}

func TestRootCommandIncludesFormSnapshotCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"form", "snapshot"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "snapshot" {
		t.Fatalf("expected form snapshot command, got %#v", cmd)
	}
	for _, name := range []string{"out", "session"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected form snapshot command to define --%s", name)
		}
	}
	if cmd.Flags().Lookup("designer") != nil {
		t.Fatal("form snapshot command should not expose --designer")
	}
}

func TestRootCommandIncludesFormBuildCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"form", "build"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "build" {
		t.Fatalf("expected form build command, got %#v", cmd)
	}
	for _, name := range []string{"overwrite", "session", "no-save"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected form build command to define --%s", name)
		}
	}
}

func TestRootCommandIncludesFormApplyCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"form", "apply"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "apply" {
		t.Fatalf("expected form apply command, got %#v", cmd)
	}
	if !cmd.Hidden {
		t.Fatal("expected form apply command to be hidden")
	}
	for _, name := range []string{"session", "no-save"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected form apply command to define --%s", name)
		}
	}
}

func TestRootCommandIncludesFormExportImageCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"form", "export-image"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "export-image" {
		t.Fatalf("expected form export-image command, got %#v", cmd)
	}
	for _, name := range []string{"out", "initializer", "overwrite", "session"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected form export-image command to define --%s", name)
		}
	}
}

func TestRootCommandIncludesInspectFormCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"inspect", "form"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "form" {
		t.Fatalf("expected inspect form command, got %#v", cmd)
	}
	for _, name := range []string{"runtime", "designer", "both", "initializer", "session"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected inspect form command to define --%s", name)
		}
	}
}

func TestRootCommandIncludesExportImageCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"export-image"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "export-image" {
		t.Fatalf("expected export-image command, got %#v", cmd)
	}
	for _, name := range []string{"sheet", "range", "out", "output-dir", "name", "format", "overwrite", "session"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected export-image command to define --%s", name)
		}
	}
}

func TestRootCommandIncludesEditCommands(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	for _, args := range [][]string{
		{"edit", "cell"},
		{"edit", "range"},
		{"edit", "formula"},
		{"edit", "rows"},
		{"edit", "columns"},
	} {
		cmd, _, err := root.Find(args)
		if err != nil {
			t.Fatal(err)
		}
		if cmd == nil || cmd.Name() != args[len(args)-1] {
			t.Fatalf("expected command %v, got %#v", args, cmd)
		}
	}

	cell, _, err := root.Find([]string{"edit", "cell"})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"sheet", "cell", "value", "formula", "fill", "events", "session"} {
		if cell.Flags().Lookup(name) == nil {
			t.Fatalf("expected edit cell to define --%s", name)
		}
	}
	formula, _, err := root.Find([]string{"edit", "formula"})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"sheet", "range", "formula", "formula-r1c1", "events", "calculate", "session"} {
		if formula.Flags().Lookup(name) == nil {
			t.Fatalf("expected edit formula to define --%s", name)
		}
	}
}

func TestBuildExportImageOptionsValidatesAndNormalizes(t *testing.T) {
	opts, err := buildExportImageOptions(" build\\Book.xlsm ", " QR ", "ae31:a1", "", " artifacts\\images ", " qr-demo ", " png ", true, true, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if opts.WorkbookPath != "build\\Book.xlsm" {
		t.Fatalf("workbook = %q", opts.WorkbookPath)
	}
	if opts.Sheet != "QR" {
		t.Fatalf("sheet = %q", opts.Sheet)
	}
	if opts.Range != "A1:AE31" {
		t.Fatalf("range = %q, want A1:AE31", opts.Range)
	}
	if opts.OutputDir != "artifacts\\images" || opts.Name != "qr-demo" || opts.Format != "png" {
		t.Fatalf("unexpected output opts: %#v", opts)
	}
	if !opts.Overwrite || !opts.Session {
		t.Fatalf("expected overwrite/session to be preserved: %#v", opts)
	}
}

func TestBuildExportImageOptionsRejectsInvalidCombinations(t *testing.T) {
	_, err := buildExportImageOptions("", "", "A1:B2", "", "", "", "png", false, false, excel.CommandOptions{})
	if err == nil || !strings.Contains(err.Error(), "--sheet is required") {
		t.Fatalf("expected missing sheet error, got %v", err)
	}
	_, err = buildExportImageOptions("", "QR", "bad", "", "", "", "png", false, false, excel.CommandOptions{})
	if err == nil || !strings.Contains(err.Error(), "--range") {
		t.Fatalf("expected range validation error, got %v", err)
	}
	_, err = buildExportImageOptions("", "QR", "A1:B2", "out.png", "artifacts", "", "png", false, false, excel.CommandOptions{})
	if err == nil || !strings.Contains(err.Error(), "--out cannot be combined") {
		t.Fatalf("expected out/output-dir conflict, got %v", err)
	}
	_, err = buildExportImageOptions("", "QR", "A1:B2", "", "", "nested\\qr.png", "png", false, false, excel.CommandOptions{})
	if err == nil || !strings.Contains(err.Error(), "--name must be a filename") {
		t.Fatalf("expected name validation error, got %v", err)
	}
	_, err = buildExportImageOptions("", "QR", "A1:B2", "", "", "qr:demo", "png", false, false, excel.CommandOptions{})
	if err == nil || !strings.Contains(err.Error(), "invalid Windows characters") {
		t.Fatalf("expected invalid Windows character error, got %v", err)
	}
	_, err = buildExportImageOptions("", "QR", "A1:B2", "", "", "qr\x1fdemo", "png", false, false, excel.CommandOptions{})
	if err == nil || !strings.Contains(err.Error(), "invalid Windows characters") {
		t.Fatalf("expected control-character validation error, got %v", err)
	}
}

func TestBuildFormSnapshotOptionsValidatesAndNormalizes(t *testing.T) {
	stderr := bytes.Buffer{}
	opts, err := buildFormSnapshotOptions(" UserForm1 ", " artifacts\\UserForm1.form.yaml ", true, excel.CommandOptions{Stderr: &stderr})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Inspect.Name != "UserForm1" || opts.Inspect.Basis != "designer" {
		t.Fatalf("inspect opts = %#v", opts.Inspect)
	}
	if opts.Inspect.StrictDesigner {
		t.Fatalf("form snapshot should use non-executing designer opts = %#v", opts.Inspect)
	}
	if !opts.Inspect.Session || opts.Inspect.Keepalive.Stderr != &stderr {
		t.Fatalf("command/session opts = %#v", opts.Inspect)
	}
	if opts.OutPath != "artifacts\\UserForm1.form.yaml" {
		t.Fatalf("out path = %q", opts.OutPath)
	}
}

func TestBuildFormSnapshotOptionsRejectsMissingRequirements(t *testing.T) {
	if _, err := buildFormSnapshotOptions("UserForm1", "", false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--out is required") {
		t.Fatalf("expected out requirement error, got %v", err)
	}
	if _, err := buildFormSnapshotOptions("", "artifacts\\UserForm1.form.yaml", false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "form name is required") {
		t.Fatalf("expected form name error, got %v", err)
	}
}

func TestBuildFormExportImageOptionsValidatesAndNormalizes(t *testing.T) {
	stderr := bytes.Buffer{}
	opts, err := buildFormExportImageOptions(" UserForm1 ", " artifacts\\UserForm1.png ", " InitializeForm ", true, true, excel.CommandOptions{Stderr: &stderr})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Name != "UserForm1" || opts.OutPath != "artifacts\\UserForm1.png" || opts.Initializer != "InitializeForm" {
		t.Fatalf("unexpected form export-image opts: %#v", opts)
	}
	if !opts.Overwrite || !opts.Session || opts.Keepalive.Stderr != &stderr {
		t.Fatalf("unexpected command/session opts: %#v", opts)
	}
}

func TestBuildFormExportImageOptionsRejectsMissingRequirements(t *testing.T) {
	if _, err := buildFormExportImageOptions("", "artifacts\\UserForm1.png", "", false, false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "form name is required") {
		t.Fatalf("expected form name error, got %v", err)
	}
	if _, err := buildFormExportImageOptions("UserForm1", "", "", false, false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--out is required") {
		t.Fatalf("expected out requirement error, got %v", err)
	}
}

func TestBuildFormWriteOptionsValidatesAndNormalizes(t *testing.T) {
	root := t.TempDir()
	specPath := filepath.Join(root, "specs", "UserForm1.form.yaml")
	if err := os.MkdirAll(filepath.Dir(specPath), 0o755); err != nil {
		t.Fatal(err)
	}
	body := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\ncontrols:\n  - id: txt_customer\n    name: txtCustomer\n    type: TextBox\nwarnings: []\n"
	if err := os.WriteFile(specPath, []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	stderr := bytes.Buffer{}
	opts, err := buildFormWriteOptions(" build ", specPath, true, true, true, excel.CommandOptions{Stderr: &stderr}, root)
	if err != nil {
		t.Fatal(err)
	}
	if opts.Action != "build" || opts.Spec.Form.Name != "UserForm1" {
		t.Fatalf("unexpected form write opts: %#v", opts)
	}
	if !opts.Overwrite || !opts.Session || !opts.NoSave {
		t.Fatalf("expected overwrite/session/no-save to be preserved: %#v", opts)
	}
	if opts.Keepalive.Stderr != &stderr {
		t.Fatalf("unexpected command opts: %#v", opts.Keepalive)
	}
	if !strings.HasSuffix(opts.SpecInput.DisplayPath, "specs/UserForm1.form.yaml") {
		t.Fatalf("unexpected display path: %q", opts.SpecInput.DisplayPath)
	}
}

func TestBuildFormWriteOptionsRejectsInvalidRequirements(t *testing.T) {
	root := t.TempDir()
	if _, err := buildFormWriteOptions("apply", "missing.form.yaml", false, false, true, excel.CommandOptions{}, root); err == nil || !strings.Contains(err.Error(), "--no-save requires --session") {
		t.Fatalf("expected no-save/session error, got %v", err)
	}
	if _, err := buildFormWriteOptions("noop", "missing.form.yaml", false, false, false, excel.CommandOptions{}, root); err == nil || !strings.Contains(err.Error(), "unsupported form action") {
		t.Fatalf("expected action error, got %v", err)
	}
}

func TestBuildFormWriteOptionsRejectsSnapshotOnlyControlPlaceholder(t *testing.T) {
	root := t.TempDir()
	specPath := filepath.Join(root, "UserForm1.yaml")
	body := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\ncontrols:\n  - id: control_001\n    name: VendorControl1\n    type: Control\n    unsupported: [controlType]\nwarnings: []\n"
	if err := os.WriteFile(specPath, []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := buildFormWriteOptions("build", specPath, false, false, false, excel.CommandOptions{}, root)
	var specErr *forms.SpecError
	if !errors.As(err, &specErr) {
		t.Fatalf("error = %#v, want SpecError", err)
	}
	if specErr.Code != "spec_validation_failed" || specErr.Field != "controls[0].type" || len(specErr.Issues) != 1 || specErr.Issues[0].Code != "UFV006" {
		t.Fatalf("error = %#v", specErr)
	}
}

func TestBuildEditCellOptionsValidatesAndNormalizes(t *testing.T) {
	value := "ABC123"
	opts, err := buildEditCellOptions(" build\\Book.xlsm ", " Input ", " b2 ", "", " on ", &value, nil, true, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if opts.WorkbookPath != "build\\Book.xlsm" || opts.Sheet != "Input" || opts.Cell != "B2" {
		t.Fatalf("unexpected normalized edit cell opts: %#v", opts)
	}
	if opts.Value == nil || *opts.Value != "ABC123" {
		t.Fatalf("value = %#v", opts.Value)
	}
	if opts.Events != excel.EditEventOn || !opts.Session {
		t.Fatalf("unexpected event/session opts: %#v", opts)
	}
}

func TestBuildEditCellOptionsRejectsInvalidCombinations(t *testing.T) {
	value := "ABC123"
	formula := "=A1+B1"
	if _, err := buildEditCellOptions("", "Input", "B2", "", "keep", &value, nil, false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--session") {
		t.Fatalf("expected session requirement error, got %v", err)
	}
	if _, err := buildEditCellOptions("", "Input", "B2", "", "keep", nil, nil, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "exactly one") {
		t.Fatalf("expected missing mutation error, got %v", err)
	}
	if _, err := buildEditCellOptions("", "Input", "B2", "", "keep", &value, &formula, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "exactly one") {
		t.Fatalf("expected multi mutation error, got %v", err)
	}
	if _, err := buildEditCellOptions("", "Input", "B2", "#12", "keep", nil, nil, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "#RGB") {
		t.Fatalf("expected invalid color error, got %v", err)
	}
	if _, err := buildEditCellOptions("", "Input", "B2", "#fff", "off", nil, nil, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--events applies") {
		t.Fatalf("expected fill/events conflict, got %v", err)
	}
}

func TestBuildEditRangeOptionsValidatesAndNormalizes(t *testing.T) {
	opts, err := buildEditRangeOptions(" build\\Book.xlsm ", " QR ", "ae31:a1", "#fff", "", true, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if opts.WorkbookPath != "build\\Book.xlsm" || opts.Sheet != "QR" || opts.Range != "A1:AE31" || opts.Fill != "#FFFFFF" {
		t.Fatalf("unexpected edit range opts: %#v", opts)
	}
	if _, err := buildEditRangeOptions("", "QR", "A1:B2", "#fff", "", false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--session") {
		t.Fatalf("expected session requirement error, got %v", err)
	}
}

func TestBuildEditFormulaOptionsValidatesAndNormalizes(t *testing.T) {
	formula := "=RC[-2]*RC[-1]"
	opts, err := buildEditFormulaOptions(" build\\Book.xlsm ", " Invoice ", "d1001:d2", " off ", nil, &formula, true, true, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if opts.WorkbookPath != "build\\Book.xlsm" || opts.Sheet != "Invoice" || opts.Range != "D2:D1001" {
		t.Fatalf("unexpected normalized edit formula opts: %#v", opts)
	}
	if opts.FormulaR1C1 == nil || *opts.FormulaR1C1 != "=RC[-2]*RC[-1]" {
		t.Fatalf("formula-r1c1 = %#v", opts.FormulaR1C1)
	}
	if opts.Events != excel.EditEventOff || !opts.Calculate || !opts.Session {
		t.Fatalf("unexpected formula event/calculate/session opts: %#v", opts)
	}
}

func TestBuildEditFormulaOptionsRejectsInvalidCombinations(t *testing.T) {
	formula := "=B2*C2"
	formulaR1C1 := "=RC[-2]*RC[-1]"
	if _, err := buildEditFormulaOptions("", "Invoice", "D2:D1001", "keep", nil, &formulaR1C1, false, false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--session") {
		t.Fatalf("expected session requirement error, got %v", err)
	}
	if _, err := buildEditFormulaOptions("", "", "D2:D1001", "keep", nil, &formulaR1C1, false, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--sheet") {
		t.Fatalf("expected sheet error, got %v", err)
	}
	if _, err := buildEditFormulaOptions("", "Invoice", "", "keep", nil, &formulaR1C1, false, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--range") {
		t.Fatalf("expected range error, got %v", err)
	}
	if _, err := buildEditFormulaOptions("", "Invoice", "D2:D1001", "keep", nil, nil, false, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "exactly one") {
		t.Fatalf("expected missing formula error, got %v", err)
	}
	if _, err := buildEditFormulaOptions("", "Invoice", "D2:D1001", "keep", &formula, &formulaR1C1, false, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "exactly one") {
		t.Fatalf("expected formula conflict, got %v", err)
	}
	if _, err := buildEditFormulaOptions("", "Invoice", "D2:D1001", "bad", nil, &formulaR1C1, false, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--events") {
		t.Fatalf("expected events error, got %v", err)
	}
}

func TestBuildEditRowsAndColumnsOptionsValidateSelectors(t *testing.T) {
	rows, err := buildEditRowsOptions("", "QR", "31:1", 12, true, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if rows.Rows != "1:31" {
		t.Fatalf("rows selector = %q", rows.Rows)
	}
	columns, err := buildEditColumnsOptions("", "QR", "ae:a", 2.2, true, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if columns.Columns != "A:AE" {
		t.Fatalf("columns selector = %q", columns.Columns)
	}
	if _, err := buildEditRowsOptions("", "QR", "1:31", 12, false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--session") {
		t.Fatalf("expected session requirement error, got %v", err)
	}
	if _, err := buildEditColumnsOptions("", "QR", "A:AE", 2.2, false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--session") {
		t.Fatalf("expected session requirement error, got %v", err)
	}
	if _, err := buildEditRowsOptions("", "QR", "0", 12, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--rows") {
		t.Fatalf("expected invalid rows error, got %v", err)
	}
	if _, err := buildEditColumnsOptions("", "QR", "A:3", 2.2, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--columns") {
		t.Fatalf("expected invalid columns error, got %v", err)
	}
}

func TestBuildEditSheetAddOptionsValidatesAndNormalizes(t *testing.T) {
	opts, err := buildEditSheetAddOptions(" build\\Book.xlsm ", " Config ", " Products ", "", true, true, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if opts.WorkbookPath != "build\\Book.xlsm" || opts.Name != "Config" || opts.Before != "Products" || opts.After != "" || !opts.IfMissing || !opts.Session {
		t.Fatalf("unexpected edit sheet add opts: %#v", opts)
	}
}

func TestBuildEditSheetAddOptionsRejectsInvalidCombinations(t *testing.T) {
	if _, err := buildEditSheetAddOptions("", "Config", "", "", false, false, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--session") {
		t.Fatalf("expected session requirement error, got %v", err)
	}
	if _, err := buildEditSheetAddOptions("", "", "", "", false, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--name") {
		t.Fatalf("expected name error, got %v", err)
	}
	if _, err := buildEditSheetAddOptions("", "Bad/Name", "", "", false, true, excel.CommandOptions{}); err == nil || !errors.Is(err, errInvalidWorksheetName) {
		t.Fatalf("expected invalid worksheet name error, got %v", err)
	}
	if _, err := buildEditSheetAddOptions("", strings.Repeat("A", 32), "", "", false, true, excel.CommandOptions{}); err == nil || !errors.Is(err, errInvalidWorksheetName) {
		t.Fatalf("expected long worksheet name error, got %v", err)
	}
	if _, err := buildEditSheetAddOptions("", "'Config", "", "", false, true, excel.CommandOptions{}); err == nil || !errors.Is(err, errInvalidWorksheetName) {
		t.Fatalf("expected apostrophe worksheet name error, got %v", err)
	}
	if _, err := buildEditSheetAddOptions("", "Config", "Products", "Invoices", false, true, excel.CommandOptions{}); err == nil || !strings.Contains(err.Error(), "--before and --after") {
		t.Fatalf("expected before/after conflict, got %v", err)
	}
}

func TestRootCommandIncludesEditSheetAddCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"edit", "sheet", "add"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "add" {
		t.Fatalf("expected edit sheet add command, got %#v", cmd)
	}
	for _, name := range []string{"name", "before", "after", "if-missing", "session"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected edit sheet add to define --%s", name)
		}
	}
}

func TestRootCommandIncludesUIButtonCommands(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	for _, args := range [][]string{
		{"ui", "button", "add"},
		{"ui", "button", "list"},
		{"ui", "button", "remove"},
	} {
		cmd, _, err := root.Find(args)
		if err != nil {
			t.Fatal(err)
		}
		if cmd == nil || cmd.Name() != args[len(args)-1] {
			t.Fatalf("expected command %v, got %#v", args, cmd)
		}
	}

	add, _, err := root.Find([]string{"ui", "button", "add"})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"sheet", "cell", "text", "macro", "id", "width", "height", "create-sheet", "verify-macro", "session"} {
		if add.Flags().Lookup(name) == nil {
			t.Fatalf("expected ui button add to define --%s", name)
		}
	}

	list, _, err := root.Find([]string{"ui", "button", "list"})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"sheet", "session"} {
		if list.Flags().Lookup(name) == nil {
			t.Fatalf("expected ui button list to define --%s", name)
		}
	}

	remove, _, err := root.Find([]string{"ui", "button", "remove"})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"id", "sheet", "session"} {
		if remove.Flags().Lookup(name) == nil {
			t.Fatalf("expected ui button remove to define --%s", name)
		}
	}
}

func TestBuildUIButtonAddOptionsDefaultsAndNormalizesID(t *testing.T) {
	opts, err := buildUIButtonAddOptions(excel.UIButtonAddOptions{
		Sheet:       " Menu ",
		Cell:        " B2 ",
		Text:        " Run ",
		Macro:       " Main.RunAggregation ",
		Width:       160,
		Height:      40,
		CreateSheet: true,
		VerifyMacro: true,
	})
	if err != nil {
		t.Fatal(err)
	}
	if opts.ID != "main-runaggregation" {
		t.Fatalf("id = %q, want main-runaggregation", opts.ID)
	}
	if opts.Sheet != "Menu" || opts.Cell != "B2" || opts.Text != "Run" || opts.Macro != "Main.RunAggregation" {
		t.Fatalf("unexpected trimmed opts: %#v", opts)
	}
	if !opts.CreateSheet || !opts.VerifyMacro {
		t.Fatalf("expected boolean flags to be preserved: %#v", opts)
	}
}

func TestBuildUIButtonAddOptionsValidatesRequiredFields(t *testing.T) {
	_, err := buildUIButtonAddOptions(excel.UIButtonAddOptions{Sheet: "Menu", Cell: "B2", Text: "Run", Width: 160, Height: 40})
	if err == nil || !strings.Contains(err.Error(), "--macro is required") {
		t.Fatalf("expected macro required error, got %v", err)
	}
	_, err = buildUIButtonAddOptions(excel.UIButtonAddOptions{Sheet: "Menu", Cell: "B2", Text: "Run", Macro: "Main.Run", Width: 0, Height: 40})
	if err == nil || !strings.Contains(err.Error(), "--width") {
		t.Fatalf("expected width error, got %v", err)
	}
}

func TestBuildUIButtonAddOptionsPreservesSessionFlag(t *testing.T) {
	opts, err := buildUIButtonAddOptions(excel.UIButtonAddOptions{
		Sheet:   "Menu",
		Cell:    "B2",
		Text:    "Run",
		Macro:   "Main.Run",
		Width:   160,
		Height:  40,
		Session: true,
	})
	if err != nil {
		t.Fatal(err)
	}
	if !opts.Session {
		t.Fatalf("expected Session to be preserved as true, got false")
	}
}

func TestBuildUIButtonAddOptionsDefaultsSessionFalse(t *testing.T) {
	opts, err := buildUIButtonAddOptions(excel.UIButtonAddOptions{
		Sheet:  "Menu",
		Cell:   "B2",
		Text:   "Run",
		Macro:  "Main.Run",
		Width:  160,
		Height: 40,
	})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Session {
		t.Fatalf("expected Session to default to false, got true")
	}
}

func TestBuildUIButtonRemoveOptionsPreservesSessionFlag(t *testing.T) {
	opts, err := buildUIButtonRemoveOptions(excel.UIButtonRemoveOptions{
		ID:      "mybutton",
		Session: true,
	})
	if err != nil {
		t.Fatal(err)
	}
	if !opts.Session {
		t.Fatalf("expected Session to be preserved as true, got false")
	}
}

func TestBuildUIButtonRemoveOptionsDefaultsSessionFalse(t *testing.T) {
	opts, err := buildUIButtonRemoveOptions(excel.UIButtonRemoveOptions{
		ID: "mybutton",
	})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Session {
		t.Fatalf("expected Session to default to false, got true")
	}
}

func TestRootCommandIncludesDiffCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"diff"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "diff" {
		t.Fatalf("expected diff command, got %#v", cmd)
	}
	for _, name := range []string{"vba-before", "vba-after"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected diff command to define --%s", name)
		}
	}
}

func TestRootCommandIncludesSkillInstallCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"skill", "install"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "install" {
		t.Fatalf("expected skill install command, got %#v", cmd)
	}
	for _, name := range []string{"agent", "target", "force"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected skill install command to define --%s", name)
		}
	}
	if usage := cmd.Flags().Lookup("agent").Usage; strings.Contains(usage, "copilot") {
		t.Fatalf("agent flag usage should not mention copilot: %q", usage)
	}
}

func TestRootCommandIncludesModuleInstallCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"module", "install"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "install" {
		t.Fatalf("expected module install command, got %#v", cmd)
	}
	if cmd.Flags().Lookup("push") == nil {
		t.Fatal("expected module install command to define --push")
	}
}

func TestRootCommandIncludesModuleNewCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"module", "new", "InvoiceProcessor"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "new" {
		t.Fatalf("expected module new command, got %#v", cmd)
	}
	if cmd.Flags().Lookup("type") == nil {
		t.Fatal("expected module new command to define --type")
	}
}

func TestRootCommandIncludesModuleRemoveAndRenameCommands(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	removeCmd, _, err := root.Find([]string{"module", "remove", "InvoiceProcessor"})
	if err != nil {
		t.Fatal(err)
	}
	if removeCmd == nil || removeCmd.Name() != "remove" {
		t.Fatalf("expected module remove command, got %#v", removeCmd)
	}

	renameCmd, _, err := root.Find([]string{"module", "rename", "OldName", "NewName"})
	if err != nil {
		t.Fatal(err)
	}
	if renameCmd == nil || renameCmd.Name() != "rename" {
		t.Fatalf("expected module rename command, got %#v", renameCmd)
	}
}

func TestModuleRemoveCommandWritesTextPushInstruction(t *testing.T) {
	dir := writeCLIModuleMutationProject(t)
	writeCLIModuleFile(t, dir, "src/modules/InvoiceProcessor.bas", `Attribute VB_Name = "InvoiceProcessor"`+"\n")

	var stdout bytes.Buffer
	a := &app{
		cwd:            dir,
		stdout:         &stdout,
		stderr:         &bytes.Buffer{},
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"module", "remove", "InvoiceProcessor"})

	if err := root.Execute(); err != nil {
		t.Fatalf("module remove command error = %v, exit = %d", err, output.ExitCode(err))
	}
	text := stdout.String()
	for _, want := range []string{`Removed module "InvoiceProcessor".`, `Run "xlflow push" to apply the change to the workbook.`} {
		if !strings.Contains(text, want) {
			t.Fatalf("expected output to contain %q:\n%s", want, text)
		}
	}
}

func TestModuleRenameCommandWritesJSON(t *testing.T) {
	dir := writeCLIModuleMutationProject(t)
	writeCLIModuleFile(t, dir, "src/modules/OldName.bas", `Attribute VB_Name = "OldName"`+"\n")

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "module", "rename", "OldName", "NewName"})

	if err := root.Execute(); err != nil {
		t.Fatalf("module rename command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var env output.Envelope
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("json output should be valid: %v\n%s", err, stdout.String())
	}
	source := env.Source.(map[string]any)
	if env.Command != "module rename" || source["operation"] != "module.rename" || source["old_name"] != "OldName" || source["new_name"] != "NewName" || source["requires_push"] != true {
		t.Fatalf("unexpected module rename payload: command=%q source=%#v", env.Command, source)
	}
	if _, err := os.Stat(filepath.Join(dir, "src", "modules", "NewName.bas")); err != nil {
		t.Fatalf("expected renamed module file: %v", err)
	}
}

func TestModuleRemoveCommandReturnsProtectedModuleCode(t *testing.T) {
	dir := writeCLIModuleMutationProject(t)
	writeCLIModuleFile(t, dir, "src/workbook/ThisWorkbook.bas", "Option Explicit\n")

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "module", "remove", "ThisWorkbook"})

	err := root.Execute()
	if err == nil {
		t.Fatal("expected module remove to fail for protected document module")
	}
	if output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("exit code = %d, want %d", output.ExitCode(err), output.ExitValidation)
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("json output should be valid: %v\n%s", decodeErr, stdout.String())
	}
	if env.Error == nil || env.Error.Code != "protected_module" {
		t.Fatalf("unexpected error: %+v", env.Error)
	}
}

func TestModuleRenameCommandReturnsStableValidationCodes(t *testing.T) {
	dir := writeCLIModuleMutationProject(t)
	writeCLIModuleFile(t, dir, "src/modules/Existing.bas", `Attribute VB_Name = "Existing"`+"\n")
	writeCLIModuleFile(t, dir, "src/classes/Collision.cls", `Attribute VB_Name = "Collision"`+"\n")

	tests := []struct {
		name string
		args []string
		code string
	}{
		{name: "invalid", args: []string{"--json", "module", "rename", "Existing", "123Bad"}, code: "module_name_invalid"},
		{name: "missing", args: []string{"--json", "module", "rename", "Missing", "NewName"}, code: "module_not_found"},
		{name: "duplicate", args: []string{"--json", "module", "rename", "Existing", "Collision"}, code: "module_already_exists"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			var stdout bytes.Buffer
			a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
			root := a.rootCommand()
			root.SetArgs(tt.args)

			err := root.Execute()
			if err == nil {
				t.Fatal("expected command to fail")
			}
			if output.ExitCode(err) != output.ExitValidation {
				t.Fatalf("exit code = %d, want %d", output.ExitCode(err), output.ExitValidation)
			}
			var env output.Envelope
			if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
				t.Fatalf("json output should be valid: %v\n%s", decodeErr, stdout.String())
			}
			if env.Error == nil || env.Error.Code != tt.code {
				t.Fatalf("error code = %+v, want %s", env.Error, tt.code)
			}
		})
	}
}

func TestRootCommandIncludesFormNewCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"form", "new", "CustomerForm"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "new" {
		t.Fatalf("expected form new command, got %#v", cmd)
	}
}

func TestRootCommandIncludesFormMigrateSidecarCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"form", "migrate", "sidecar", "CustomerForm"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "sidecar" {
		t.Fatalf("expected form migrate sidecar command, got %#v", cmd)
	}
	for _, name := range []string{"overwrite", "session"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected form migrate sidecar command to define --%s", name)
		}
	}
}

func TestNewAndInitIncludeWithSkillFlags(t *testing.T) {
	a := &app{}
	root := a.rootCommand()
	for _, command := range []string{"new", "init"} {
		cmd, _, err := root.Find([]string{command})
		if err != nil {
			t.Fatal(err)
		}
		for _, name := range []string{"with-skill", "agent"} {
			if cmd.Flags().Lookup(name) == nil {
				t.Fatalf("expected %s command to define --%s", command, name)
			}
		}
	}
}

func TestBuildStatusWarningsAndHintsSessionDirty(t *testing.T) {
	session := map[string]any{
		"active":               true,
		"save_required":        true,
		"live_newer_than_disk": true,
	}
	state := map[string]any{
		"src_newer_than_workbook":      false,
		"live_session_newer_than_disk": true,
	}
	warnings, hints := buildStatusWarningsAndHints(session, state)

	foundDirty := false
	foundLiveNewer := false
	for _, w := range warnings {
		switch w["code"] {
		case "session_dirty":
			foundDirty = true
		case "live_session_newer_than_disk":
			foundLiveNewer = true
		}
	}
	if !foundDirty {
		t.Fatal("expected session_dirty warning")
	}
	if !foundLiveNewer {
		t.Fatal("expected live_session_newer_than_disk warning")
	}

	foundSave := false
	foundSaveBeforePush := false
	for _, h := range hints {
		switch h["code"] {
		case "save_session":
			foundSave = true
		case "save_before_push":
			foundSaveBeforePush = true
		}
	}
	if !foundSave {
		t.Fatal("expected save_session hint")
	}
	if !foundSaveBeforePush {
		t.Fatal("expected save_before_push hint")
	}
}

func TestBuildStatusWarningsAndHintsSourceNewer(t *testing.T) {
	session := map[string]any{"active": false}
	state := map[string]any{
		"src_newer_than_workbook":      true,
		"live_session_newer_than_disk": false,
	}
	warnings, hints := buildStatusWarningsAndHints(session, state)

	found := false
	for _, w := range warnings {
		if w["code"] == "source_newer_than_workbook" {
			found = true
		}
	}
	if !found {
		t.Fatal("expected source_newer_than_workbook warning")
	}

	found = false
	for _, h := range hints {
		if h["code"] == "push_source" {
			found = true
		}
	}
	if !found {
		t.Fatal("expected push_source hint")
	}
}

func TestBuildStatusWarningsAndHintsSessionInactive(t *testing.T) {
	session := map[string]any{"active": false}
	state := map[string]any{
		"src_newer_than_workbook":      false,
		"live_session_newer_than_disk": false,
	}
	warnings, hints := buildStatusWarningsAndHints(session, state)

	if len(warnings) != 0 {
		t.Fatalf("expected no warnings for inactive session, got %v", warnings)
	}
	if len(hints) != 0 {
		t.Fatalf("expected no hints for inactive session, got %v", hints)
	}
}

func TestInitCommandIncludesWithModuleFlag(t *testing.T) {
	a := &app{}
	root := a.rootCommand()
	cmd, _, err := root.Find([]string{"init"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd.Flags().Lookup("with-module") == nil {
		t.Fatal("expected init command to define --with-module")
	}
	if cmd.Flags().Lookup("userform-code-source") == nil {
		t.Fatal("expected init command to define --userform-code-source")
	}
}

func TestTestCommandIncludesModuleTagAndVisibleFlags(t *testing.T) {
	a := &app{}
	root := a.rootCommand()
	cmd, _, err := root.Find([]string{"test"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd.Flags().Lookup("module") == nil {
		t.Fatal("expected test command to define --module")
	}
	if cmd.Flags().Lookup("tag") == nil {
		t.Fatal("expected test command to define --tag")
	}
	if err := cmd.ParseFlags([]string{"--visible"}); err != nil {
		t.Fatal(err)
	}
	visible, err := cmd.Flags().GetBool("visible")
	if err != nil {
		t.Fatal(err)
	}
	if !visible {
		t.Fatal("expected --visible to parse as true")
	}
}

func TestSkillInstallCommandInstallsProviderSkill(t *testing.T) {
	dir := t.TempDir()
	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"skill", "install", "--agent", "codex"})
	if err := root.Execute(); err != nil {
		t.Fatalf("skill install command error = %v, exit = %d", err, output.ExitCode(err))
	}
	if _, err := os.Stat(filepath.Join(dir, ".codex", "skills", "xlflow", "SKILL.md")); err != nil {
		t.Fatal(err)
	}
}

func TestModuleInstallCommandInstallsHelperModules(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"module", "install"})
	if err := root.Execute(); err != nil {
		t.Fatalf("module install command error = %v, exit = %d", err, output.ExitCode(err))
	}
	for _, path := range []string{
		filepath.Join(dir, "src", "modules", "Xlflow", "XlflowAssert.bas"),
		filepath.Join(dir, "src", "modules", "Xlflow", "XlflowRuntime.bas"),
		filepath.Join(dir, "src", "modules", "Xlflow", "XlflowUI.bas"),
		filepath.Join(dir, "src", "modules", "Xlflow", "XlflowDebug.bas"),
	} {
		if _, err := os.Stat(path); err != nil {
			t.Fatalf("expected installed helper module at %s: %v", path, err)
		}
	}
}

func TestModuleNewCommandCreatesModuleAndJSON(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "module", "new", "InvoiceProcessor", "--type", "standard"})
	if err := root.Execute(); err != nil {
		t.Fatalf("module new command error = %v, exit = %d", err, output.ExitCode(err))
	}
	if _, err := os.Stat(filepath.Join(dir, "src", "modules", "InvoiceProcessor.bas")); err != nil {
		t.Fatalf("expected module source: %v", err)
	}
	var env output.Envelope
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("invalid JSON: %v\n%s", err, stdout.String())
	}
	source := mapValue(env.Source)
	if env.Command != "module new" || source["kind"] != "standard" || source["name"] != "InvoiceProcessor" || source["path"] != "src/modules/InvoiceProcessor.bas" {
		t.Fatalf("unexpected module new payload: command=%q source=%#v", env.Command, source)
	}
}

func TestModuleNewCommandReturnsArgsInvalid(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "module", "new", "InvoiceProcessor"})
	err := root.Execute()
	if err == nil {
		t.Fatal("expected module new to fail without --type")
	}
	if code := output.ExitCode(err); code != output.ExitConfig {
		t.Fatalf("exit code = %d, want %d", code, output.ExitConfig)
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("invalid JSON: %v\n%s", decodeErr, stdout.String())
	}
	if env.Error == nil || env.Error.Code != "module_new_args_invalid" {
		t.Fatalf("unexpected error payload: %+v", env.Error)
	}
}

func TestModuleNewCommandReturnsValidationForExistingComponent(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "modules"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "Duplicate.bas"), []byte("existing"), 0o644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "module", "new", "Duplicate", "--type", "class"})
	err := root.Execute()
	if err == nil {
		t.Fatal("expected module new to fail for duplicate component")
	}
	if code := output.ExitCode(err); code != output.ExitValidation {
		t.Fatalf("exit code = %d, want %d", code, output.ExitValidation)
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("invalid JSON: %v\n%s", decodeErr, stdout.String())
	}
	if env.Error == nil || env.Error.Code != "module_new_failed" {
		t.Fatalf("unexpected error payload: %+v", env.Error)
	}
}

func TestFormNewCommandCreatesSidecarSourceAndJSON(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "new", "CustomerForm"})
	if err := root.Execute(); err != nil {
		t.Fatalf("form new command error = %v, exit = %d", err, output.ExitCode(err))
	}
	for _, path := range []string{
		filepath.Join(dir, "src", "forms", "code", "CustomerForm.bas"),
		filepath.Join(dir, "src", "forms", "specs", "CustomerForm.yaml"),
	} {
		if _, err := os.Stat(path); err != nil {
			t.Fatalf("expected form source %s: %v", path, err)
		}
	}
	var env output.Envelope
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		t.Fatalf("invalid JSON: %v\n%s", err, stdout.String())
	}
	source := mapValue(env.Source)
	if env.Command != "form new" || source["kind"] != "form" || source["name"] != "CustomerForm" || source["code_source"] != "sidecar" {
		t.Fatalf("unexpected form new payload: command=%q source=%#v", env.Command, source)
	}
}

func TestFormNewCommandRequiresSidecar(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.UserForm.CodeSource = "frm"
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "new", "CustomerForm"})
	err := root.Execute()
	if err == nil {
		t.Fatal("expected form new to fail in frm mode")
	}
	if code := output.ExitCode(err); code != output.ExitConfig {
		t.Fatalf("exit code = %d, want %d", code, output.ExitConfig)
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("invalid JSON: %v\n%s", decodeErr, stdout.String())
	}
	if env.Error == nil || env.Error.Code != "form_new_requires_sidecar" {
		t.Fatalf("unexpected error payload: %+v", env.Error)
	}
}

func TestFormNewCommandReturnsValidationForExistingArtifact(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "CustomerForm.bas"), []byte("existing"), 0o644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "new", "CustomerForm"})
	err := root.Execute()
	if err == nil {
		t.Fatal("expected form new to fail for existing artifact")
	}
	if code := output.ExitCode(err); code != output.ExitValidation {
		t.Fatalf("exit code = %d, want %d", code, output.ExitValidation)
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("invalid JSON: %v\n%s", decodeErr, stdout.String())
	}
	if env.Error == nil || env.Error.Code != "form_new_failed" {
		t.Fatalf("unexpected error payload: %+v", env.Error)
	}
}

func TestWriteUserFormSidecarMigrationCreatesArtifactsAndUpdatesConfig(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.UserForm.CodeSource = "frm"
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	formsDir := filepath.Join(dir, "src", "forms")
	if err := os.MkdirAll(formsDir, 0o755); err != nil {
		t.Fatal(err)
	}
	frmPath := filepath.Join(formsDir, "CustomerForm.frm")
	frmBody := "VERSION 5.00\nBegin VB.UserForm CustomerForm\nEnd\nAttribute VB_Name = \"CustomerForm\"\nAttribute VB_GlobalNameSpace = False\n\nOption Explicit\nPrivate Sub UserForm_Initialize()\nEnd Sub\n"
	if err := os.WriteFile(frmPath, []byte(frmBody), 0o644); err != nil {
		t.Fatal(err)
	}
	item := formMigrationFile{
		Name:     "CustomerForm",
		FRMPath:  frmPath,
		CodePath: filepath.Join(formsDir, "code", "CustomerForm.bas"),
		SpecPath: filepath.Join(formsDir, "specs", "CustomerForm.yaml"),
		Code:     forms.NormalizeUserFormCodeText(forms.ExtractUserFormCodeFromFRM(frmBody)),
		Spec: forms.FormSpec{
			SchemaVersion:    1,
			Kind:             "xlflow.userform",
			Basis:            "designer",
			CoordinateSystem: "parent-relative",
			Form:             forms.FormSpecForm{Name: "CustomerForm"},
			Controls:         []forms.FormSpecControl{},
			Warnings:         []forms.FormSpecWarning{},
		},
	}
	a := &app{cwd: dir}
	created, updated, skipped, err := a.writeUserFormSidecarMigration("frm", []formMigrationFile{item}, false)
	if err != nil {
		t.Fatal(err)
	}
	if len(skipped) != 0 {
		t.Fatalf("skipped = %#v, want none", skipped)
	}
	for _, want := range []string{"src/forms/code/CustomerForm.bas", "src/forms/specs/CustomerForm.yaml"} {
		if !stringSliceContains(created, want) {
			t.Fatalf("created = %#v, missing %s", created, want)
		}
	}
	if !stringSliceContains(updated, config.FileName) {
		t.Fatalf("updated = %#v, missing xlflow.toml", updated)
	}
	sidecar, err := os.ReadFile(item.CodePath)
	if err != nil {
		t.Fatal(err)
	}
	if strings.Contains(string(sidecar), "Attribute VB_") || !strings.Contains(string(sidecar), "Private Sub UserForm_Initialize") {
		t.Fatalf("unexpected sidecar code:\n%s", string(sidecar))
	}
	loaded, err := config.Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if loaded.UserForm.CodeSource != "sidecar" {
		t.Fatalf("code_source = %q, want sidecar", loaded.UserForm.CodeSource)
	}
}

func TestValidateFormMigrationConflictsRejectsExistingSpec(t *testing.T) {
	dir := t.TempDir()
	specPath := filepath.Join(dir, "src", "forms", "specs", "CustomerForm.yaml")
	if err := os.MkdirAll(filepath.Dir(specPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(specPath, []byte("existing"), 0o644); err != nil {
		t.Fatal(err)
	}
	err := validateFormMigrationConflicts(formMigrationFile{
		Name:     "CustomerForm",
		CodePath: filepath.Join(dir, "src", "forms", "code", "CustomerForm.bas"),
		SpecPath: specPath,
		Code:     "Option Explicit",
	}, false)
	if !errors.Is(err, errFormMigrateConflict) {
		t.Fatalf("expected migration conflict, got %v", err)
	}
}

func TestValidateFormMigrationConflictsChecksSpecWhenCodeMatches(t *testing.T) {
	dir := t.TempDir()
	codePath := filepath.Join(dir, "src", "forms", "code", "CustomerForm.bas")
	specPath := filepath.Join(dir, "src", "forms", "specs", "CustomerForm.yaml")
	if err := os.MkdirAll(filepath.Dir(codePath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Dir(specPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(codePath, []byte("Option Explicit\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(specPath, []byte("existing"), 0o644); err != nil {
		t.Fatal(err)
	}
	err := validateFormMigrationConflicts(formMigrationFile{
		Name:     "CustomerForm",
		CodePath: codePath,
		SpecPath: specPath,
		Code:     "Option Explicit",
	}, false)
	if !errors.Is(err, errFormMigrateConflict) || !strings.Contains(err.Error(), "Designer spec") {
		t.Fatalf("expected spec conflict, got %v", err)
	}
}

func TestCollectUserFormMigrationCandidatesRejectsDuplicateBasenames(t *testing.T) {
	dir := t.TempDir()
	formsDir := filepath.Join(dir, "src", "forms")
	for _, rel := range []string{
		filepath.Join("CalendarPicker.frm"),
		filepath.Join("Nested", "calendarpicker.frm"),
	} {
		path := filepath.Join(formsDir, rel)
		if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(path, []byte("VERSION 5.00"), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	_, err := collectUserFormMigrationCandidates(dir, formsDir, "")
	if !errors.Is(err, errFormMigrateConflict) || !strings.Contains(err.Error(), "duplicate UserForm basename") {
		t.Fatalf("expected duplicate basename conflict, got %v", err)
	}
}

func TestRejectStaleSourceForFormMigration(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	frmPath := filepath.Join(dir, "src", "forms", "CustomerForm.frm")
	if err := os.MkdirAll(filepath.Dir(workbookPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Dir(frmPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbookPath, []byte("workbook"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(frmPath, []byte("VERSION 5.00"), 0o644); err != nil {
		t.Fatal(err)
	}
	oldTime := time.Now().Add(-2 * time.Hour)
	newTime := time.Now()
	if err := os.Chtimes(workbookPath, oldTime, oldTime); err != nil {
		t.Fatal(err)
	}
	if err := os.Chtimes(frmPath, newTime, newTime); err != nil {
		t.Fatal(err)
	}
	err := (&app{cwd: dir}).rejectStaleSourceForFormMigration(cfg)
	if !errors.Is(err, errFormMigrateConflict) || !strings.Contains(err.Error(), "source files are newer") {
		t.Fatalf("expected stale source conflict, got %v", err)
	}
}

func TestWriteUserFormSidecarMigrationRetainsOutputsWhenConfigStateUnknown(t *testing.T) {
	dir := t.TempDir()
	formsDir := filepath.Join(dir, "src", "forms")
	item := formMigrationFile{
		Name:     "CustomerForm",
		CodePath: filepath.Join(formsDir, "code", "CustomerForm.bas"),
		SpecPath: filepath.Join(formsDir, "specs", "CustomerForm.yaml"),
		Code:     "Option Explicit",
		Spec: forms.FormSpec{
			SchemaVersion:    1,
			Kind:             "xlflow.userform",
			Basis:            "designer",
			CoordinateSystem: "parent-relative",
			Form:             forms.FormSpecForm{Name: "CustomerForm"},
			Controls:         []forms.FormSpecControl{},
			Warnings:         []forms.FormSpecWarning{},
		},
	}
	_, _, _, err := (&app{cwd: dir}).writeUserFormSidecarMigration("frm", []formMigrationFile{item}, false)
	if !errors.Is(err, os.ErrNotExist) || !strings.Contains(err.Error(), "configuration state unknown") || !strings.Contains(err.Error(), "manual recovery") {
		t.Fatal("expected failed update with explicit unknown-state recovery guidance", err)
	}
	for _, path := range []string{item.CodePath, item.SpecPath} {
		if _, statErr := os.Stat(path); statErr != nil {
			t.Fatalf("expected generated file retained at %s, stat err=%v", path, statErr)
		}
	}
	if _, statErr := os.Stat(filepath.Join(dir, config.FileName)); !errors.Is(statErr, os.ErrNotExist) {
		t.Fatal("failed observation created configuration", statErr)
	}
}

func TestSkillInstallCommandRefusesOverwriteUnlessForced(t *testing.T) {
	dir := t.TempDir()
	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"skill", "install", "--agent", "codex"})
	if err := root.Execute(); err != nil {
		t.Fatal(err)
	}

	root = a.rootCommand()
	root.SetArgs([]string{"skill", "install", "--agent", "codex"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("expected overwrite refusal, got err=%v exit=%d", err, output.ExitCode(err))
	}

	root = a.rootCommand()
	root.SetArgs([]string{"skill", "install", "--agent", "codex", "--force"})
	if err := root.Execute(); err != nil {
		t.Fatalf("forced skill install command error = %v, exit = %d", err, output.ExitCode(err))
	}
}

func TestSkillInstallJSONRequiresExplicitTarget(t *testing.T) {
	dir := t.TempDir()
	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "skill", "install"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("expected config error, got err=%v exit=%d", err, output.ExitCode(err))
	}
}

func TestBuildDiffOptionsRejectsPartialVBADirs(t *testing.T) {
	_, err := buildDiffOptions(".", "before.xlsx", "after.xlsx", "src1", "")
	if err == nil || !strings.Contains(err.Error(), "--vba-before and --vba-after") {
		t.Fatalf("expected vba dir pair error, got %v", err)
	}
}

func TestBuildDiffOptionsRejectsUnsupportedWorkbookExtensions(t *testing.T) {
	_, err := buildDiffOptions(".", "before.xls", "after.xlsx", "", "")
	if err == nil || !strings.Contains(err.Error(), "unsupported extension") {
		t.Fatalf("expected extension error, got %v", err)
	}
}

func TestDiffRejectsXlsbWithStructuredUnsupportedFormat(t *testing.T) {
	dir := t.TempDir()
	stdout := new(bytes.Buffer)
	a := &app{cwd: dir, stdout: stdout, stderr: new(bytes.Buffer), stdoutTerminal: func() bool { return false }}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "diff", "before.xlsb", "after.xlsm"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("expected config exit, got err=%v exit=%d output=%s", err, output.ExitCode(err), stdout.String())
	}
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatalf("json output should be valid: %v\n%s", decodeErr, stdout.String())
	}
	if env.Error == nil || env.Error.Code != "workbook_format_unsupported" {
		t.Fatalf("error = %+v, want workbook_format_unsupported", env.Error)
	}
	workbook := cliObjectMap(env.Workbook)
	if workbook["format"] != "xlsb" || workbook["capability"] != "diff" {
		t.Fatalf("workbook payload = %+v", workbook)
	}
}

func TestInspectFileModeRejectsXlsbWithStructuredUnsupportedFormat(t *testing.T) {
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte("[excel]\npath = \"build/Model.xlsb\"\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	for _, args := range [][]string{
		{"--json", "inspect", "workbook"},
		{"--json", "inspect", "sheets"},
		{"--json", "inspect", "range", "--sheet", "Sheet1", "--address", "A1:B2"},
		{"--json", "inspect", "used-range", "Sheet1"},
		{"--json", "inspect", "cell", "--sheet", "Sheet1", "--address", "A1"},
	} {
		t.Run(strings.Join(args[2:], "_"), func(t *testing.T) {
			stdout := new(bytes.Buffer)
			a := &app{cwd: dir, stdout: stdout, stderr: new(bytes.Buffer), stdoutTerminal: func() bool { return false }}
			root := a.rootCommand()
			root.SetArgs(args)

			err := root.Execute()
			if err == nil || output.ExitCode(err) != output.ExitConfig {
				t.Fatalf("expected config exit, got err=%v exit=%d output=%s", err, output.ExitCode(err), stdout.String())
			}
			var env output.Envelope
			if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
				t.Fatalf("json output should be valid: %v\n%s", decodeErr, stdout.String())
			}
			if env.Error == nil || env.Error.Code != "workbook_format_unsupported" {
				t.Fatalf("error = %+v, want workbook_format_unsupported", env.Error)
			}
			workbook := cliObjectMap(env.Workbook)
			if workbook["format"] != "xlsb" {
				t.Fatalf("workbook payload = %+v", workbook)
			}
		})
	}
}

func TestBuildInspectCellSelectorRejectsMixedSelectorForms(t *testing.T) {
	_, err := buildInspectCellSelector([]string{"Sheet1!A1"}, "Sheet1", "A1", false)
	if err == nil || !strings.Contains(err.Error(), "cannot combine") {
		t.Fatalf("expected selector conflict, got %v", err)
	}
}

func TestBuildInspectCellSelectorParsesQuotedSheetNames(t *testing.T) {
	got, err := buildInspectCellSelector([]string{"'World News'!A1:F3"}, "", "", true)
	if err != nil {
		t.Fatal(err)
	}
	if got.Sheet != "World News" || got.Address != "A1:F3" {
		t.Fatalf("selector = %#v, want World News A1:F3", got)
	}
}

func TestBuildInspectCellSelectorRejectsInvalidAddressSyntax(t *testing.T) {
	_, err := buildInspectCellSelector(nil, "Visible", "nope", false)
	if err == nil || !strings.Contains(err.Error(), "invalid address") {
		t.Fatalf("expected invalid address error, got %v", err)
	}
}

func TestCollectSourceUserFormNamesFindsRecursiveFrmFiles(t *testing.T) {
	dir := t.TempDir()
	formsDir := filepath.Join(dir, "src", "forms", "Nested")
	if err := os.MkdirAll(formsDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "CustomerForm.frm"), []byte("VERSION 5.00"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(formsDir, "OrderForm.frm"), []byte("VERSION 5.00"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(formsDir, "OrderForm.frx"), []byte{0x00}, 0o644); err != nil {
		t.Fatal(err)
	}

	got := collectSourceUserFormNames(filepath.Join(dir, "src", "forms"))
	want := []string{"CustomerForm", "OrderForm"}
	if !reflect.DeepEqual(got, want) {
		t.Fatalf("collectSourceUserFormNames() = %#v, want %#v", got, want)
	}
}

func TestInspectSourceUserFormMessagesReturnsWarningAndHint(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := os.MkdirAll(filepath.Join(dir, cfg.Src.Forms), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, cfg.Src.Forms, "UserForm1.frm"), []byte("VERSION 5.00"), 0o644); err != nil {
		t.Fatal(err)
	}

	warnings, hints := inspectSourceUserFormMessages(dir, cfg)
	if len(warnings) != 1 || warnings[0]["code"] != "userform_inspect_saved_file" {
		t.Fatalf("warnings = %#v", warnings)
	}
	if got := fmt.Sprint(warnings[0]["message"]); !strings.Contains(got, "UserForm1") {
		t.Fatalf("warning message = %q", got)
	}
	if len(hints) != 1 || hints[0]["code"] != "userform_planned_commands" {
		t.Fatalf("hints = %#v", hints)
	}
}

func TestDiffCommandReturnsSuccessWhenDifferencesExist(t *testing.T) {
	dir := t.TempDir()
	beforePath := filepath.Join(dir, "before.xlsx")
	afterPath := filepath.Join(dir, "after.xlsx")
	before := excelize.NewFile()
	if err := before.SetCellValue("Sheet1", "A1", "old"); err != nil {
		t.Fatal(err)
	}
	if err := before.SaveAs(beforePath); err != nil {
		t.Fatal(err)
	}
	after := excelize.NewFile()
	if err := after.SetCellValue("Sheet1", "A1", "new"); err != nil {
		t.Fatal(err)
	}
	if err := after.SaveAs(afterPath); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"diff", beforePath, afterPath})
	if err := root.Execute(); err != nil {
		t.Fatalf("diff command error = %v, exit = %d", err, output.ExitCode(err))
	}
}

func TestInspectRangeCommandWritesJSONEnvelope(t *testing.T) {
	dir := t.TempDir()
	createInspectCommandFixture(t, dir)

	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "inspect", "range", "--sheet", "Visible", "--address", "A1:C2"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect range error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Command string         `json:"command"`
		Inspect map[string]any `json:"inspect"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Command != "inspect" {
		t.Fatalf("command = %q, want inspect", got.Command)
	}
	if got.Inspect["target"] != "range" {
		t.Fatalf("target = %#v, want range", got.Inspect["target"])
	}
	rangeMap, ok := got.Inspect["range"].(map[string]any)
	if !ok {
		t.Fatalf("range payload = %#v", got.Inspect["range"])
	}
	if rangeMap["range"] != "A1:C2" {
		t.Fatalf("range = %#v, want A1:C2", rangeMap["range"])
	}
}

func TestInspectRangeCommandIncludesStyleMetadataInJSONEnvelope(t *testing.T) {
	dir := t.TempDir()
	createInspectCommandFixture(t, dir)

	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "inspect", "range", "--sheet", "Visible", "--address", "A1:C2", "--include-style"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect range include-style error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Inspect map[string]any `json:"inspect"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Inspect["target_info"] == nil {
		t.Fatalf("target_info missing from inspect payload: %s", stdout.String())
	}
	rangeMap, ok := got.Inspect["range"].(map[string]any)
	if !ok {
		t.Fatalf("range payload = %#v", got.Inspect["range"])
	}
	if rangeMap["style_included"] != true {
		t.Fatalf("style_included = %#v, want true", rangeMap["style_included"])
	}
	if _, ok := rangeMap["cells"].([]any); !ok {
		t.Fatalf("cells payload missing from include-style output: %s", stdout.String())
	}
	if _, ok := rangeMap["rows"].([]any); !ok {
		t.Fatalf("rows payload missing from include-style output: %s", stdout.String())
	}
	if _, ok := rangeMap["columns"].([]any); !ok {
		t.Fatalf("columns payload missing from include-style output: %s", stdout.String())
	}
	if _, ok := rangeMap["merged_ranges"].([]any); !ok {
		t.Fatalf("merged_ranges payload missing from include-style output: %s", stdout.String())
	}
}

func TestInspectRangeCommandWritesMarkdown(t *testing.T) {
	dir := t.TempDir()
	createInspectCommandFixture(t, dir)

	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"inspect", "range", "--sheet", "Visible", "--address", "A1:C2", "--format", "markdown"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect range markdown error = %v, exit = %d", err, output.ExitCode(err))
	}

	text := stdout.String()
	if !strings.Contains(text, "Snapshot: saved workbook file") {
		t.Fatalf("markdown output = %q, want snapshot note", text)
	}
	if !strings.Contains(text, "Sheet: Visible") {
		t.Fatalf("markdown output = %q, want sheet header", text)
	}
	if !strings.Contains(text, "| C1 | C2 | C3 |") {
		t.Fatalf("markdown output = %q, want markdown table", text)
	}
}

func TestInspectWorkbookJSONIncludesTargetAndSessionState(t *testing.T) {
	dir := t.TempDir()
	createInspectCommandFixture(t, dir)

	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "inspect", "workbook"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect workbook json error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Target  map[string]any `json:"target"`
		Session map[string]any `json:"session"`
		Inspect map[string]any `json:"inspect"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Target["kind"] != "file" {
		t.Fatalf("target = %#v", got.Target)
	}
	if got.Session["active"] != false {
		t.Fatalf("session = %#v", got.Session)
	}
	if _, ok := got.Session["running"]; ok {
		t.Fatalf("inspect session must not contain running field (status-specific contract)")
	}
	if _, ok := got.Session["workbook_open"]; ok {
		t.Fatalf("inspect session must not contain workbook_open field (status-specific contract)")
	}
	if _, ok := got.Session["metadata"]; ok {
		t.Fatalf("inspect session must not contain metadata field (status-specific contract)")
	}
	if _, ok := got.Inspect["target_info"].(map[string]any); !ok {
		t.Fatalf("inspect target_info missing: %s", stdout.String())
	}
}

func TestBuildInspectFormBasisDefaultsToRuntime(t *testing.T) {
	got, err := buildInspectFormBasis(false, false, false)
	if err != nil {
		t.Fatal(err)
	}
	if got != "runtime" {
		t.Fatalf("basis = %q, want runtime", got)
	}
}

func TestBuildInspectFormBasisRejectsConflictingModes(t *testing.T) {
	_, err := buildInspectFormBasis(true, true, false)
	if err == nil || !strings.Contains(err.Error(), "choose only one") {
		t.Fatalf("expected conflicting mode error, got %v", err)
	}
}

func TestBuildInspectFormOptionsRejectsInitializerForDesigner(t *testing.T) {
	_, err := buildInspectFormOptions("UserForm1", "designer", "InitializeForm", false, excel.CommandOptions{})
	if err == nil || !strings.Contains(err.Error(), "--initializer can only be used") {
		t.Fatalf("expected initializer validation error, got %v", err)
	}
}

func TestStaleFileInspectHintsQuoteSelectors(t *testing.T) {
	hints := staleFileInspectHints("range", "World News", "A1:B2")
	if len(hints) == 0 {
		t.Fatal("expected hints")
	}
	message, _ := hints[0]["message"].(string)
	if !strings.Contains(message, "--sheet \"World News\" --address \"A1:B2\"") {
		t.Fatalf("unexpected inspect hint message: %q", message)
	}

	usedRangeHints := staleFileInspectHints("used-range", "Quarterly Report")
	usedRangeMessage, _ := usedRangeHints[0]["message"].(string)
	if !strings.Contains(usedRangeMessage, "--sheet \"Quarterly Report\"") {
		t.Fatalf("unexpected used-range hint message: %q", usedRangeMessage)
	}
}

func TestInspectStateForWorkbookIncludesWorkbookNameFallback(t *testing.T) {
	a := &app{}
	workbookPath := filepath.Join("build", "World News.xlsm")
	_, session, _ := a.inspectStateForWorkbook(config.Config{}, workbookPath)
	if got := session["workbook_name"]; got != filepath.Base(workbookPath) {
		t.Fatalf("workbook_name = %v, want %q", got, filepath.Base(workbookPath))
	}
}

func TestInspectStateForWorkbookExcludesStatusOnlyFields(t *testing.T) {
	_, session, _ := new(app).inspectStateForWorkbook(config.Config{}, filepath.Join("build", "Book.xlsm"))

	statusOnly := []string{"running", "workbook_open", "metadata"}
	for _, field := range statusOnly {
		if _, ok := session[field]; ok {
			t.Errorf("inspectStateForWorkbook must not include field %q (leaks session-status-specific fields into inspect output)", field)
		}
	}
}

func TestInspectFormCommandUsesInspectFormArgsInvalidCode(t *testing.T) {
	useWindowsExcelHostForTest(t)
	var stdout bytes.Buffer
	a := &app{
		cwd:    t.TempDir(),
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "inspect", "form", "UserForm1", "--designer", "--initializer", "InitializeForm"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("expected config failure, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code string `json:"code"`
		} `json:"error"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse inspect form error output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "inspect_form_args_invalid" {
		t.Fatalf("unexpected inspect form error payload: %+v", got)
	}
}

func TestFormSnapshotCommandUsesFormSnapshotArgsInvalidCode(t *testing.T) {
	useWindowsExcelHostForTest(t)
	var stdout bytes.Buffer
	a := &app{
		cwd:    t.TempDir(),
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "snapshot", "UserForm1", "--out", "artifacts\\UserForm1.form.txt"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("expected config failure, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code string `json:"code"`
		} `json:"error"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse form snapshot error output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "form_snapshot_args_invalid" {
		t.Fatalf("unexpected form snapshot error payload: %+v", got)
	}
}

func TestFormBuildCommandReturnsSpecParseMetadata(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	specPath := filepath.Join(dir, "src", "forms", "specs", "UserForm1.yaml")
	if err := os.MkdirAll(filepath.Dir(specPath), 0o755); err != nil {
		t.Fatal(err)
	}
	body := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\n  caption: -\ncontrols: []\nwarnings: []\n"
	if err := os.WriteFile(specPath, []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "build", specPath})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected validation failure, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code string `json:"code"`
		} `json:"error"`
		Spec map[string]any `json:"spec"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse form build error output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "spec_parse_failed" {
		t.Fatalf("unexpected form build error payload: %+v", got)
	}
	if got.Spec["format"] != "yaml" || got.Spec["path"] != "src/forms/specs/UserForm1.yaml" {
		t.Fatalf("unexpected spec metadata: %+v", got.Spec)
	}
	if suggestion, _ := got.Spec["suggestion"].(string); !strings.Contains(suggestion, `caption: ""`) {
		t.Fatalf("unexpected suggestion: %+v", got.Spec)
	}
}

func TestFormBuildReturnsStrictSpecValidationIssuesBeforeConfig(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	specPath := filepath.Join(dir, "src", "forms", "specs", "UserForm1.yaml")
	if err := os.MkdirAll(filepath.Dir(specPath), 0o755); err != nil {
		t.Fatal(err)
	}
	body := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\ncontrols:\n  - id: label_status\n    name: LabelStatus\n    type: Label\n    list: [A, B]\n  - id: label_status\n    name: ButtonOK\n    type: CommandButton\n    selectedIndex: 0\nwarnings: []\n"
	if err := os.WriteFile(specPath, []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "build", specPath})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected validation failure, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code string `json:"code"`
		} `json:"error"`
		Spec struct {
			Field  string `json:"field"`
			Issues []struct {
				Code  string `json:"code"`
				Field string `json:"field"`
			} `json:"issues"`
		} `json:"spec"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse form build validation output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "spec_validation_failed" {
		t.Fatalf("unexpected form build validation payload: %+v", got)
	}
	if got.Spec.Field != "controls[0].list" {
		t.Fatalf("first field = %q", got.Spec.Field)
	}
	if len(got.Spec.Issues) < 3 {
		t.Fatalf("issues = %+v", got.Spec.Issues)
	}
	if !hasCLISpecIssue(got.Spec.Issues, "UFV005", "controls[0].list") ||
		!hasCLISpecIssue(got.Spec.Issues, "UFV007", "controls[1].id") ||
		!hasCLISpecIssue(got.Spec.Issues, "UFV005", "controls[1].selectedIndex") {
		t.Fatalf("unexpected spec issues: %+v", got.Spec.Issues)
	}
}

func hasCLISpecIssue(issues []struct {
	Code  string `json:"code"`
	Field string `json:"field"`
}, code, field string) bool {
	for _, issue := range issues {
		if issue.Code == code && issue.Field == field {
			return true
		}
	}
	return false
}

func TestFormBuildSidecarModeRunsSourcePreflightBeforeExcel(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "specs"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[userform]
code_source = "sidecar"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	specPath := filepath.Join(dir, "src", "forms", "specs", "UserForm1.yaml")
	specBody := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\ncontrols: []\nwarnings: []\n"
	if err := os.WriteFile(specPath, []byte(specBody), 0o644); err != nil {
		t.Fatal(err)
	}
	sidecarBody := "Option Explicit\n\nPublic Sub BreakAnalyzer()\n  Dim ws As Worksheet\n  Set ws = ThisWorkbook.Worksheets(1)\n  ws.DisplayGridlines = True\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "UserForm1.bas"), []byte(sidecarBody), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "build", "src/forms/specs/UserForm1.yaml"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected validation failure, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code  string `json:"code"`
			Phase string `json:"phase"`
		} `json:"error"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse form build preflight output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Phase != "preflight" {
		t.Fatalf("unexpected form build preflight payload: %+v", got)
	}
	if got.Error.Code != "analyze_failed" && got.Error.Code != "source_preflight_failed" {
		t.Fatalf("unexpected preflight error code: %+v", got)
	}
}

func TestFormBuildSidecarModeSyncsEmbeddedCodeBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "specs"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[userform]
code_source = "sidecar"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	specPath := filepath.Join(dir, "src", "forms", "specs", "UserForm1.yaml")
	specBody := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\ncontrols: []\nwarnings: []\n"
	if err := os.WriteFile(specPath, []byte(specBody), 0o644); err != nil {
		t.Fatal(err)
	}
	frmBody := "VERSION 5.00\nBegin {GUID} UserForm1\nEnd\nAttribute VB_Name = \"UserForm1\"\nAttribute VB_GlobalNameSpace = False\n\nOption Explicit\n\nPrivate Sub UserForm_Initialize()\n    Dim version As String\n    version = \"frm\"\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "UserForm1.frm"), []byte(frmBody), 0o644); err != nil {
		t.Fatal(err)
	}
	sidecarBody := "Option Explicit\n\nPrivate Sub UserForm_Initialize()\n    Dim version As String\n    version = \"sidecar\"\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "UserForm1.bas"), []byte(sidecarBody), 0o644); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	cfg, err := config.Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if err := a.runUserFormCodeSourcePreflight("form build", cfg, map[string]bool{"UserForm1": true}); err != nil {
		t.Fatalf("runUserFormCodeSourcePreflight() error = %v, exit = %d", err, output.ExitCode(err))
	}
	rewritten, err := os.ReadFile(filepath.Join(dir, "src", "forms", "UserForm1.frm"))
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(string(rewritten), `version = "sidecar"`) || strings.Contains(string(rewritten), `version = "frm"`) {
		t.Fatalf("frm artifact was not synchronized from sidecar:\n%s", string(rewritten))
	}
}

func TestFormBuildSidecarModeRejectsAttributeContaminatedSidecarBeforeExcel(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "specs"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[userform]
code_source = "sidecar"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	specPath := filepath.Join(dir, "src", "forms", "specs", "UserForm1.yaml")
	specBody := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\ncontrols: []\nwarnings: []\n"
	if err := os.WriteFile(specPath, []byte(specBody), 0o644); err != nil {
		t.Fatal(err)
	}
	frmBody := "VERSION 5.00\nBegin {GUID} UserForm1\nEnd\nAttribute VB_Name = \"UserForm1\"\nAttribute VB_GlobalNameSpace = False\n\nOption Explicit\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "UserForm1.frm"), []byte(frmBody), 0o644); err != nil {
		t.Fatal(err)
	}
	sidecarBody := "Attribute VB_Name = \"UserForm1\"\nOption Explicit\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "UserForm1.bas"), []byte(sidecarBody), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "build", "src/forms/specs/UserForm1.yaml"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected validation failure, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code  string `json:"code"`
			Phase string `json:"phase"`
		} `json:"error"`
		Issues []struct {
			Code       string `json:"code"`
			File       string `json:"file"`
			Line       int    `json:"line"`
			Suggestion string `json:"suggestion"`
		} `json:"issues"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse form build contaminated-sidecar output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "source_preflight_failed" || got.Error.Phase != "preflight" {
		t.Fatalf("unexpected contaminated-sidecar preflight payload: %+v", got)
	}
	if len(got.Issues) != 1 || got.Issues[0].Code != "FRM202" || got.Issues[0].Line != 1 {
		t.Fatalf("unexpected contaminated-sidecar issues: %+v", got.Issues)
	}
	if !strings.Contains(got.Issues[0].Suggestion, "Attribute VB_*") {
		t.Fatalf("unexpected suggestion: %+v", got.Issues[0])
	}
}

func TestFormApplySidecarModeRunsPreflightBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "specs"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[userform]
code_source = "sidecar"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	specPath := filepath.Join(dir, "src", "forms", "specs", "UserForm1.yaml")
	specBody := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\ncontrols: []\nwarnings: []\n"
	if err := os.WriteFile(specPath, []byte(specBody), 0o644); err != nil {
		t.Fatal(err)
	}
	frmBody := "VERSION 5.00\nBegin {GUID} UserForm1\nEnd\nAttribute VB_Name = \"UserForm1\"\nAttribute VB_GlobalNameSpace = False\n\nOption Explicit\n\nPrivate Sub UserForm_Initialize()\n    Dim version As String\n    version = \"frm\"\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "UserForm1.frm"), []byte(frmBody), 0o644); err != nil {
		t.Fatal(err)
	}
	sidecarBody := "Option Explicit\n\nPrivate Sub UserForm_Initialize()\n    Dim version As String\n    version = \"sidecar\"\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "UserForm1.bas"), []byte(sidecarBody), 0o644); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	cfg, err := config.Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	opts := formWriteCommandOptions{
		Action: "apply",
		Spec: forms.FormSpec{
			Form: forms.FormSpecForm{Name: "UserForm1"},
		},
	}
	frmPath := filepath.Join(dir, "src", "forms", "UserForm1.frm")
	beforeCanceled, err := os.ReadFile(frmPath)
	if err != nil {
		t.Fatal(err)
	}
	canceled, cancel := context.WithCancel(context.Background())
	cancel()
	if err := a.runFormWritePreflight(canceled, "form apply", cfg, opts); !errors.Is(err, context.Canceled) {
		t.Fatalf("canceled runFormWritePreflight() error = %v, want context.Canceled", err)
	}
	afterCanceled, err := os.ReadFile(frmPath)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(afterCanceled, beforeCanceled) {
		t.Fatalf("canceled runFormWritePreflight() modified %s", frmPath)
	}
	if err := a.runFormWritePreflight(context.Background(), "form apply", cfg, opts); err != nil {
		t.Fatalf("runFormWritePreflight() error = %v, exit = %d", err, output.ExitCode(err))
	}
	rewritten, err := os.ReadFile(frmPath)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(rewritten, beforeCanceled) {
		t.Fatalf("form apply preflight rewrote a tracked compatibility artifact:\n%s", string(rewritten))
	}
}

func TestInspectSymbolsJSONEnvelope(t *testing.T) {
	dir := t.TempDir()
	writeInspectSymbolsFixture(t, dir, filepath.Join("src", "modules"))

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "inspect", "symbols"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect symbols json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var got struct {
		Status  string `json:"status"`
		Command string `json:"command"`
		Inspect struct {
			Target  string `json:"target"`
			Source  string `json:"source"`
			Root    string `json:"root"`
			Summary struct {
				Files   int `json:"files"`
				Symbols int `json:"symbols"`
			} `json:"summary"`
			Files []struct {
				Path       string `json:"path"`
				ModuleName string `json:"moduleName"`
				Symbols    []struct {
					Name string `json:"name"`
					Kind string `json:"kind"`
				} `json:"symbols"`
			} `json:"files"`
		} `json:"inspect"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("failed to parse inspect symbols output: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK || got.Command != "inspect" || got.Inspect.Target != "symbols" || got.Inspect.Source != "tree_sitter_vba" {
		t.Fatalf("unexpected envelope: %+v", got)
	}
	if got.Inspect.Root != "src" || got.Inspect.Summary.Files != 1 || len(got.Inspect.Files) != 1 {
		t.Fatalf("unexpected inspect summary: %+v", got.Inspect)
	}
	if got.Inspect.Files[0].Path != "src/modules/Main.bas" || got.Inspect.Files[0].ModuleName != "Main" {
		t.Fatalf("unexpected file result: %+v", got.Inspect.Files[0])
	}
	found := false
	for _, symbol := range got.Inspect.Files[0].Symbols {
		if symbol.Name == "Run" && symbol.Kind == "sub" {
			found = true
		}
	}
	if !found {
		t.Fatalf("Run symbol missing: %+v", got.Inspect.Files[0].Symbols)
	}
}

func TestTestListJSONEnvelope(t *testing.T) {
	dir := t.TempDir()
	writeTestListFixture(t, dir)

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "test", "list"})

	if err := root.Execute(); err != nil {
		t.Fatalf("test list json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var got struct {
		Status  string `json:"status"`
		Command string `json:"command"`
		Tests   struct {
			Root    string `json:"root"`
			Summary struct {
				Files int `json:"files"`
				Tests int `json:"tests"`
			} `json:"summary"`
			Items []struct {
				ID            string   `json:"id"`
				Module        string   `json:"module"`
				Name          string   `json:"name"`
				QualifiedName string   `json:"qualified_name"`
				SourcePath    string   `json:"source_path"`
				Line          int      `json:"line"`
				Tags          []string `json:"tags"`
				ExpectedError *struct {
					Number      int    `json:"number"`
					Description string `json:"description"`
					Source      string `json:"source"`
				} `json:"expected_error"`
			} `json:"items"`
		} `json:"tests"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("failed to parse test list output: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK || got.Command != "test list" {
		t.Fatalf("unexpected envelope: %+v", got)
	}
	if got.Tests.Root != "src" || got.Tests.Summary.Files != 1 || got.Tests.Summary.Tests != 2 || len(got.Tests.Items) != 2 {
		t.Fatalf("unexpected test payload: %+v", got.Tests)
	}
	first := got.Tests.Items[0]
	if first.ID != "SmokeTests.TestAlpha" || first.Module != "SmokeTests" || first.Name != "TestAlpha" || first.QualifiedName != "SmokeTests.TestAlpha" {
		t.Fatalf("unexpected first test: %+v", first)
	}
	if first.SourcePath != "src/modules/SmokeTests.bas" || first.Line <= 0 {
		t.Fatalf("unexpected first test location: %+v", first)
	}
	if strings.Join(first.Tags, ",") != "fast,smoke" {
		t.Fatalf("unexpected tags: %+v", first.Tags)
	}
	if first.ExpectedError == nil || first.ExpectedError.Number != 5 || first.ExpectedError.Description != "Invalid value" || first.ExpectedError.Source != "ParserModule" {
		t.Fatalf("unexpected expected error: %+v", first.ExpectedError)
	}
}

func TestTestListJSONDuplicateProcedureInSameModuleIsValidationFailure(t *testing.T) {
	dir := t.TempDir()
	writeTestListFixture(t, dir)
	body := `Attribute VB_Name = "SmokeTests"
Option Explicit

Public Sub TestAlpha()
End Sub

Public Sub testalpha()
End Sub
`
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "SmokeTests.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "test", "list"})

	err := root.Execute()
	if err == nil {
		t.Fatal("test list json error = nil, want duplicate validation error")
	}
	if got := output.ExitCode(err); got != output.ExitValidation {
		t.Fatalf("exit code = %d, want %d", got, output.ExitValidation)
	}
	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code string `json:"code"`
		} `json:"error"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("failed to parse test list failure output: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "duplicate_test_name" {
		t.Fatalf("unexpected failure envelope: %+v", got)
	}
}

func TestTestListJSONInvalidMetadataIsValidationFailure(t *testing.T) {
	dir := t.TempDir()
	writeTestListFixture(t, dir)
	body := `Attribute VB_Name = "SmokeTests"
Option Explicit

'@ExpectedError(foo)
Public Sub TestAlpha()
End Sub
`
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "SmokeTests.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "test", "list"})

	err := root.Execute()
	if err == nil {
		t.Fatal("test list json error = nil, want metadata validation error")
	}
	if got := output.ExitCode(err); got != output.ExitValidation {
		t.Fatalf("exit code = %d, want %d", got, output.ExitValidation)
	}
	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code    string `json:"code"`
			Message string `json:"message"`
		} `json:"error"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("failed to parse test list failure output: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "invalid_test_metadata" {
		t.Fatalf("unexpected failure envelope: %+v", got)
	}
	if !strings.Contains(got.Error.Message, "SmokeTests") || !strings.Contains(got.Error.Message, ":4") {
		t.Fatalf("metadata error is not source-aware: %q", got.Error.Message)
	}
}

func TestInspectSymbolsStandaloneFormatJSON(t *testing.T) {
	dir := t.TempDir()
	writeInspectSymbolsFixture(t, dir, filepath.Join("src", "modules"))

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"inspect", "--format", "json", "symbols"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect symbols format json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var got map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("failed to parse standalone inspect output: %v\n%s", err, stdout.String())
	}
	if got["status"] != nil || got["command"] != nil {
		t.Fatalf("standalone inspect output should not be envelope: %+v", got)
	}
	if got["target"] != "symbols" || got["source"] != "tree_sitter_vba" {
		t.Fatalf("unexpected standalone payload: %+v", got)
	}
}

func TestInspectSymbolsTextAndPath(t *testing.T) {
	dir := t.TempDir()
	writeInspectSymbolsFixture(t, dir, "custom-src")

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"inspect", "symbols", "--path", "custom-src"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect symbols text error = %v, exit = %d", err, output.ExitCode(err))
	}
	got := stdout.String()
	for _, want := range []string{"custom-src/Main.bas", "Module Main", "Public Sub Run()"} {
		if !strings.Contains(got, want) {
			t.Fatalf("inspect symbols text missing %q:\n%s", want, got)
		}
	}
}

func TestInspectCallsJSONEnvelope(t *testing.T) {
	dir := t.TempDir()
	writeInspectCallsFixture(t, dir, filepath.Join("src", "modules"))

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "inspect", "calls"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect calls json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var got struct {
		Status  string `json:"status"`
		Command string `json:"command"`
		Inspect struct {
			Target  string `json:"target"`
			Source  string `json:"source"`
			Root    string `json:"root"`
			Summary struct {
				Files int `json:"files"`
				Calls int `json:"calls"`
			} `json:"summary"`
			Calls []struct {
				File   string `json:"file"`
				Module string `json:"module"`
				Caller struct {
					QualifiedName string `json:"qualifiedName"`
				} `json:"caller"`
				Callee struct {
					Text     string `json:"text"`
					BaseName string `json:"baseName"`
				} `json:"callee"`
				Resolution struct {
					Status string `json:"status"`
				} `json:"resolution"`
			} `json:"calls"`
		} `json:"inspect"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("failed to parse inspect calls output: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK || got.Command != "inspect" || got.Inspect.Target != "calls" || got.Inspect.Source != "tree_sitter_vba" {
		t.Fatalf("unexpected envelope: %+v", got)
	}
	if got.Inspect.Root != "src" || got.Inspect.Summary.Files != 1 || got.Inspect.Summary.Calls == 0 {
		t.Fatalf("unexpected inspect summary: %+v", got.Inspect)
	}
	found := false
	for _, call := range got.Inspect.Calls {
		if call.Callee.Text == "BuildReport" && call.Caller.QualifiedName == "Main.Run" && call.Resolution.Status == "matched" {
			found = true
		}
	}
	if !found {
		t.Fatalf("BuildReport call missing: %+v", got.Inspect.Calls)
	}
}

func TestInspectCallsTextPathAndFilters(t *testing.T) {
	dir := t.TempDir()
	writeInspectCallsFixture(t, dir, "custom-src")

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"inspect", "calls", "--path", "custom-src", "--from", "Main.Run", "--to", "BuildReport"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect calls text error = %v, exit = %d", err, output.ExitCode(err))
	}
	got := stdout.String()
	for _, want := range []string{"custom-src/Main.bas", "Main.Run", "-> BuildReport"} {
		if !strings.Contains(got, want) {
			t.Fatalf("inspect calls text missing %q:\n%s", want, got)
		}
	}
	if strings.Contains(got, "Debug.Print") {
		t.Fatalf("inspect calls filter included Debug.Print:\n%s", got)
	}
}

func TestImpactJSONAndText(t *testing.T) {
	dir := t.TempDir()
	writeInspectCallsFixture(t, dir, filepath.Join("src", "modules"))

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "impact", "Main.Run"})
	if err := root.Execute(); err != nil {
		t.Fatalf("impact json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var got struct {
		Status  string `json:"status"`
		Command string `json:"command"`
		Impact  struct {
			Traversal struct {
				Direction string `json:"direction"`
				Depth     int    `json:"depth"`
			} `json:"traversal"`
			Target struct {
				ID struct {
					QualifiedName string `json:"qualified_name"`
				} `json:"id"`
			} `json:"target"`
			DirectCallees []struct {
				ID struct {
					QualifiedName string `json:"qualified_name"`
				} `json:"id"`
			} `json:"direct_callees"`
		} `json:"impact"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("parse impact JSON: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK || got.Command != "impact" || got.Impact.Target.ID.QualifiedName != "Main.Run" || got.Impact.Traversal.Direction != "both" || got.Impact.Traversal.Depth != 1 {
		t.Fatalf("impact envelope = %+v", got)
	}
	if len(got.Impact.DirectCallees) != 1 || got.Impact.DirectCallees[0].ID.QualifiedName != "Main.BuildReport" {
		t.Fatalf("direct callees = %+v", got.Impact.DirectCallees)
	}

	stdout.Reset()
	a = &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root = a.rootCommand()
	root.SetArgs([]string{"impact", "Main.Run", "--path", filepath.Join("src", "modules")})
	if err := root.Execute(); err != nil {
		t.Fatalf("impact text error = %v", err)
	}
	for _, want := range []string{"Impact: Main.Run", "Traversal: both, depth 1", "direct callees: 1", "Direct callees: Main.BuildReport"} {
		if !strings.Contains(stdout.String(), want) {
			t.Fatalf("impact text missing %q:\n%s", want, stdout.String())
		}
	}
}

func TestImpactTargetAndArgumentFailuresAreStructured(t *testing.T) {
	dir := t.TempDir()
	writeInspectCallsFixture(t, dir, filepath.Join("src", "modules"))
	for _, tt := range []struct {
		args []string
		code string
		exit int
	}{
		{[]string{"--json", "impact", "Missing.Run"}, "impact_target_not_found", output.ExitValidation},
		{[]string{"--json", "impact", "Run"}, "impact_args_invalid", output.ExitConfig},
		{[]string{"--json", "impact", "Main.Run", "--direction", "sideways"}, "impact_args_invalid", output.ExitConfig},
		{[]string{"--json", "impact", "Main.Run", "--depth", "-1"}, "impact_args_invalid", output.ExitConfig},
	} {
		var stdout bytes.Buffer
		a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
		root := a.rootCommand()
		root.SetArgs(tt.args)
		err := root.Execute()
		if err == nil || output.ExitCode(err) != tt.exit {
			t.Fatalf("args %v: err=%v exit=%d", tt.args, err, output.ExitCode(err))
		}
		var payload struct {
			Error struct {
				Code string `json:"code"`
			} `json:"error"`
		}
		if unmarshalErr := json.Unmarshal(stdout.Bytes(), &payload); unmarshalErr != nil || payload.Error.Code != tt.code {
			t.Fatalf("args %v: payload=%s error=%v", tt.args, stdout.String(), unmarshalErr)
		}
	}
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "Main.cls"), []byte("VERSION 1.0 CLASS\nAttribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "impact", "Main.Run"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("ambiguous target error=%v exit=%d", err, output.ExitCode(err))
	}
	var ambiguous struct {
		Error struct {
			Code    string            `json:"code"`
			Details []json.RawMessage `json:"details"`
		} `json:"error"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &ambiguous); unmarshalErr != nil || ambiguous.Error.Code != "impact_target_ambiguous" || len(ambiguous.Error.Details) != 2 {
		t.Fatalf("ambiguous payload=%s error=%v", stdout.String(), unmarshalErr)
	}
}

func TestGraphDependenciesJSONTextAndModuleFilter(t *testing.T) {
	dir := t.TempDir()
	writeInspectCallsFixture(t, dir, filepath.Join("src", "modules"))

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "graph", "dependencies", "--module", "main"})
	if err := root.Execute(); err != nil {
		t.Fatalf("graph dependencies json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var got struct {
		Status  string `json:"status"`
		Command string `json:"command"`
		Graph   struct {
			Target string `json:"target"`
			Nodes  []struct {
				ID string `json:"id"`
			} `json:"nodes"`
			Edges []struct {
				Kind string `json:"kind"`
			} `json:"edges"`
			UncertainEdges []json.RawMessage `json:"uncertain_edges"`
		} `json:"graph"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("parse graph dependencies JSON: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK || got.Command != "graph dependencies" || got.Graph.Target != "dependencies" || len(got.Graph.Nodes) == 0 || len(got.Graph.Edges) != 2 {
		t.Fatalf("graph dependencies envelope = %+v", got)
	}

	stdout.Reset()
	a = &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root = a.rootCommand()
	root.SetArgs([]string{"graph", "dependencies"})
	if err := root.Execute(); err != nil {
		t.Fatalf("graph dependencies text error = %v", err)
	}
	for _, want := range []string{"Nodes:", "Confirmed edges:", "calls:"} {
		if !strings.Contains(stdout.String(), want) {
			t.Fatalf("graph dependencies text missing %q:\n%s", want, stdout.String())
		}
	}
}

func TestInspectCallsMarkdownRemainsGroupedByFileAndCaller(t *testing.T) {
	dir := t.TempDir()
	writeInspectCallsFixture(t, dir, filepath.Join("src", "modules"))

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"inspect", "calls", "--format", "markdown", "--from", "Main.Run", "--to", "BuildReport"})

	if err := root.Execute(); err != nil {
		t.Fatalf("inspect calls markdown error = %v, exit = %d", err, output.ExitCode(err))
	}
	got := stdout.String()
	for _, want := range []string{
		"Source: src",
		"### `src/modules/Main.bas`",
		"#### `Main.Run`",
		"- `BuildReport` at `src/modules/Main.bas:",
	} {
		if !strings.Contains(got, want) {
			t.Fatalf("inspect calls markdown missing %q:\n%s", want, got)
		}
	}
	if strings.Contains(got, "Debug.Print") {
		t.Fatalf("inspect calls markdown filter included Debug.Print:\n%s", got)
	}
}

func writeInspectSymbolsFixture(t *testing.T, dir, sourceDir string) {
	t.Helper()
	if err := os.MkdirAll(filepath.Join(dir, sourceDir), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	body := `Attribute VB_Name = "Main"
Option Explicit
Public Sub Run()
End Sub
`
	if err := os.WriteFile(filepath.Join(dir, sourceDir, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
}

func TestTestListJSONIncludesSkipTodoMetadata(t *testing.T) {
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "modules"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte("[excel]\npath = \"build/Book.xlsm\"\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	body := `Attribute VB_Name = "StatusTests"
Option Explicit

'@Skip("Requires Access")
Public Sub TestAccess()
End Sub

'@Todo
Public Sub TestExporter()
End Sub
`
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "StatusTests.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "test", "list"})

	if err := root.Execute(); err != nil {
		t.Fatalf("test list json error = %v, exit = %d", err, output.ExitCode(err))
	}
	var got struct {
		Tests struct {
			Items []struct {
				ID         string `json:"id"`
				StatusHint string `json:"status_hint"`
				Skip       *struct {
					Reason string `json:"reason"`
				} `json:"skip"`
				Todo *struct {
					Reason string `json:"reason"`
				} `json:"todo"`
			} `json:"items"`
		} `json:"tests"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("failed to parse test list output: %v\n%s", err, stdout.String())
	}
	if len(got.Tests.Items) != 2 {
		t.Fatalf("items = %+v", got.Tests.Items)
	}
	if got.Tests.Items[0].StatusHint != "skipped" || got.Tests.Items[0].Skip == nil || got.Tests.Items[0].Skip.Reason != "Requires Access" {
		t.Fatalf("unexpected skip item: %+v", got.Tests.Items[0])
	}
	if got.Tests.Items[1].StatusHint != "todo" || got.Tests.Items[1].Todo == nil || got.Tests.Items[1].Todo.Reason != "" {
		t.Fatalf("unexpected todo item: %+v", got.Tests.Items[1])
	}
}

func writeTestListFixture(t *testing.T, dir string) {
	t.Helper()
	if err := os.MkdirAll(filepath.Join(dir, "src", "modules"), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	body := `Attribute VB_Name = "SmokeTests"
Option Explicit

'@Tag("smoke")
'@ExpectedError(5, "Invalid value", "ParserModule")
'@Tag("fast")
Public Sub TestAlpha()
End Sub

Public Sub Beta_Test()
End Sub

Private Sub TestPrivate()
End Sub

Public Sub HelperWithArg(ByVal value As Long)
End Sub
`
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "SmokeTests.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
}

func writeInspectCallsFixture(t *testing.T, dir, sourceDir string) {
	t.Helper()
	if err := os.MkdirAll(filepath.Join(dir, sourceDir), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	body := `Attribute VB_Name = "Main"
Option Explicit
Public Sub Run()
    BuildReport 1, 2
    Debug.Print "done"
End Sub

Public Sub BuildReport(ByVal first As Long, ByVal second As Long)
End Sub
`
	if err := os.WriteFile(filepath.Join(dir, sourceDir, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
}

func TestPushRejectsAttributeContaminatedUserFormSidecarBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "modules"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "classes"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "workbook"), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[userform]
code_source = "sidecar"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	frmBody := "VERSION 5.00\nBegin {GUID} UserForm1\nEnd\nAttribute VB_Name = \"UserForm1\"\nAttribute VB_GlobalNameSpace = False\n\nOption Explicit\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "UserForm1.frm"), []byte(frmBody), 0o644); err != nil {
		t.Fatal(err)
	}
	sidecarBody := "Attribute VB_Name = \"UserForm1\"\nOption Explicit\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "UserForm1.bas"), []byte(sidecarBody), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected validation failure, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code  string `json:"code"`
			Phase string `json:"phase"`
		} `json:"error"`
		Issues []struct {
			Code string `json:"code"`
			File string `json:"file"`
			Line int    `json:"line"`
		} `json:"issues"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse push contaminated-sidecar output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "source_preflight_failed" || got.Error.Phase != "preflight" {
		t.Fatalf("unexpected push contaminated-sidecar payload: %+v", got)
	}
	if len(got.Issues) != 1 || got.Issues[0].Code != "FRM202" || got.Issues[0].Line != 1 {
		t.Fatalf("unexpected push contaminated-sidecar issues: %+v", got.Issues)
	}
}

func TestPushRejectsBareDialogCallsWhenXlflowUIIsPresentBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	for _, subdir := range []string{
		filepath.Join("src", "modules"),
		filepath.Join("src", "classes"),
		filepath.Join("src", "forms"),
		filepath.Join("src", "workbook"),
	} {
		if err := os.MkdirAll(filepath.Join(dir, subdir), 0o755); err != nil {
			t.Fatal(err)
		}
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	uiBody := `Attribute VB_Name = "XlflowUI"
Option Explicit
Public Function MsgBox(ByVal Id As String, ByVal Prompt As String) As VbMsgBoxResult
End Function
`
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "XlflowUI.bas"), []byte(uiBody), 0o644); err != nil {
		t.Fatal(err)
	}
	mainBody := `Attribute VB_Name = "Main"
Option Explicit
Public Sub Run()
    MsgBox "Done"
End Sub
`
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "Main.bas"), []byte(mainBody), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected validation failure, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code  string `json:"code"`
			Phase string `json:"phase"`
		} `json:"error"`
		Issues []struct {
			Code       string `json:"code"`
			File       string `json:"file"`
			Line       int    `json:"line"`
			Kind       string `json:"kind"`
			Symbol     string `json:"symbol"`
			Suggestion string `json:"suggestion"`
		} `json:"issues"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse push XlflowUI collision output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code != "lint_failed" || got.Error.Phase != "preflight" {
		t.Fatalf("unexpected push XlflowUI collision payload: %+v", got)
	}
	if len(got.Issues) != 1 || got.Issues[0].Code != "VB028" || got.Issues[0].File != "src/modules/Main.bas" || got.Issues[0].Line != 4 {
		t.Fatalf("unexpected push XlflowUI collision issues: %+v", got.Issues)
	}
	if got.Issues[0].Kind != "xlflowui_name_collision" || got.Issues[0].Symbol != "MsgBox" || !strings.Contains(got.Issues[0].Suggestion, "VBA.Interaction.MsgBox") {
		t.Fatalf("unexpected VB028 metadata: %+v", got.Issues[0])
	}
}

func TestPushCanonicalSpecIgnoresStaleCompatibilityArtifact(t *testing.T) {
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "specs"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "modules"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "classes"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "workbook"), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[userform]
code_source = "sidecar"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	specBody := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: RegistrationForm\ncontrols: []\nwarnings: []\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "specs", "RegistrationForm.yaml"), []byte(specBody), 0o644); err != nil {
		t.Fatal(err)
	}
	frmBody := "VERSION 5.00\nBegin {GUID} RegistrationForm\nEnd\nAttribute VB_Name = \"UserForm1\"\nAttribute VB_GlobalNameSpace = False\n\nOption Explicit\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "RegistrationForm.frm"), []byte(frmBody), 0o644); err != nil {
		t.Fatal(err)
	}
	sidecarBody := "Option Explicit\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "RegistrationForm.bas"), []byte(sidecarBody), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})

	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitEnvironment {
		t.Fatalf("expected the missing workbook to fail after source validation, got err=%v exit=%d", err, output.ExitCode(err))
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code  string `json:"code"`
			Phase string `json:"phase"`
		} `json:"error"`
		Issues []struct {
			Code string `json:"code"`
			File string `json:"file"`
			Line int    `json:"line"`
		} `json:"issues"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse push spec/artifact mismatch output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Status != output.StatusFailed || got.Error.Code == "source_preflight_failed" || got.Error.Phase == "preflight" {
		t.Fatalf("unexpected push spec/artifact mismatch payload: %+v", got)
	}
	if len(got.Issues) != 0 {
		t.Fatalf("canonical spec was blocked by compatibility issues: %+v", got.Issues)
	}
	unchanged, readErr := os.ReadFile(filepath.Join(dir, "src", "forms", "RegistrationForm.frm"))
	if readErr != nil || string(unchanged) != frmBody {
		t.Fatalf("canonical push rewrote tracked compatibility source: %v", readErr)
	}
}

func TestFormBuildSidecarModePreflightIgnoresOtherForms(t *testing.T) {
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "specs"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(filepath.Join(dir, "src", "forms", "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	configBody := `[project]
entry = "Main.Run"

[excel]
path = "build/missing.xlsm"

[userform]
code_source = "sidecar"
`
	if err := os.WriteFile(filepath.Join(dir, config.FileName), []byte(configBody), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "specs", "UserForm1.yaml"), []byte("schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: UserForm1\ncontrols: []\nwarnings: []\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "UserForm1.bas"), []byte("Option Explicit\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	staleFrm := "VERSION 5.00\nBegin {GUID} UserForm2\nEnd\nAttribute VB_Name = \"UserForm2\"\nAttribute VB_GlobalNameSpace = False\n\nOption Explicit\n\nPublic Sub BreakAnalyzer()\n  Dim ws As Worksheet\n  Set ws = ThisWorkbook.Worksheets(1)\n  ws.DisplayGridlines = True\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "UserForm2.frm"), []byte(staleFrm), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "src", "forms", "code", "UserForm2.bas"), []byte("Option Explicit\n"), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "form", "build", "src/forms/specs/UserForm1.yaml"})

	err := root.Execute()
	if err == nil {
		t.Fatal("expected form build to fail after preflight because workbook path is missing")
	}

	var got struct {
		Status string `json:"status"`
		Error  struct {
			Code  string `json:"code"`
			Phase string `json:"phase"`
		} `json:"error"`
	}
	if unmarshalErr := json.Unmarshal(stdout.Bytes(), &got); unmarshalErr != nil {
		t.Fatalf("failed to parse form build output: %v\n%s", unmarshalErr, stdout.String())
	}
	if got.Error.Phase == "preflight" && (got.Error.Code == "analyze_failed" || got.Error.Code == "source_preflight_failed") {
		t.Fatalf("unrelated UserForm2 should not block UserForm1 build preflight: %+v", got)
	}
}

func TestBuildRunOptionsRejectsConflictingSaveFlags(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Args: []string{"string:hello"}, Save: true, SaveAs: "build\\result.xlsm"})
	if err == nil || !strings.Contains(err.Error(), "--save and --save-as cannot be combined") {
		t.Fatalf("expected save conflict error, got %v", err)
	}
}

func TestRunCommandRejectsNoSaveCombinedWithSaveFlags(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	var stdout bytes.Buffer
	var stderr bytes.Buffer
	root.SetOut(&stdout)
	root.SetErr(&stderr)
	root.SetArgs([]string{"--json", "run", "Main.Run", "--no-save", "--save"})

	err := root.Execute()
	if err == nil {
		t.Fatal("expected run command to reject --no-save with --save")
	}
}

func TestBuildRunOptionsParsesTypedArguments(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Workbook: "fixtures\\Book.xlsm", Args: []string{"string:hello", "int:7", "double:3.5", "bool:true"}, Headless: true})
	if err != nil {
		t.Fatal(err)
	}

	want := []excel.RunArgument{
		{Type: "string", Value: "hello"},
		{Type: "int", Value: "7"},
		{Type: "double", Value: "3.5"},
		{Type: "bool", Value: "true"},
	}
	if opts.Macro != "Main.Run" {
		t.Fatalf("macro = %q, want Main.Run", opts.Macro)
	}
	if opts.WorkbookPath != "fixtures\\Book.xlsm" {
		t.Fatalf("workbook path = %q", opts.WorkbookPath)
	}
	if opts.Mode != "headless" {
		t.Fatalf("mode = %q, want headless", opts.Mode)
	}
	if opts.RuntimeMode != excel.RuntimeModeHeadless || opts.RuntimeSource != excel.RuntimeSourceCommand {
		t.Fatalf("runtime = (%q, %q), want (%q, %q)", opts.RuntimeMode, opts.RuntimeSource, excel.RuntimeModeHeadless, excel.RuntimeSourceCommand)
	}
	if opts.Timeout != 5*time.Minute {
		t.Fatalf("timeout = %s", opts.Timeout)
	}
	if opts.Keepalive.Stderr != nil {
		t.Fatalf("command stderr = %#v, want nil", opts.Keepalive.Stderr)
	}
	if !reflect.DeepEqual(opts.Args, want) {
		t.Fatalf("run args = %#v, want %#v", opts.Args, want)
	}
}

func TestBuildRunOptionsParsesUIResponses(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", MsgBox: []string{"confirm-save=yes"}, InputBox: []string{"customer-name=John"}})
	if err != nil {
		t.Fatal(err)
	}
	if got := opts.UIResponses.MsgBox["confirm_save"]; got != "yes" {
		t.Fatalf("msgbox response = %q, want yes", got)
	}
	if got := opts.UIResponses.Input["customer_name"]; got != "John" {
		t.Fatalf("input response = %q, want John", got)
	}
}

func TestBuildRunOptionsParsesFileDialogResponses(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", FileDialog: []string{"get-open:source-files=C:\\tmp\\a.txt", "get-open:source-files=C:\\tmp\\b.txt", "save-as:result-file=C:\\tmp\\out.xlsx"}})
	if err != nil {
		t.Fatal(err)
	}
	if len(opts.UIResponses.FileDialog) != 2 {
		t.Fatalf("file dialog responses = %#v, want 2 entries", opts.UIResponses.FileDialog)
	}
	openDialog := opts.UIResponses.FileDialog[0]
	if openDialog.Kind != "get-open" || openDialog.DialogID != "source_files" {
		t.Fatalf("open dialog = %#v", openDialog)
	}
	if !reflect.DeepEqual(openDialog.Values, []string{"C:\\tmp\\a.txt", "C:\\tmp\\b.txt"}) {
		t.Fatalf("open dialog values = %#v", openDialog.Values)
	}
	saveDialog := opts.UIResponses.FileDialog[1]
	if saveDialog.Kind != "save-as" || saveDialog.DialogID != "result_file" {
		t.Fatalf("save dialog = %#v", saveDialog)
	}
	if !reflect.DeepEqual(saveDialog.Values, []string{"C:\\tmp\\out.xlsx"}) {
		t.Fatalf("save dialog values = %#v", saveDialog.Values)
	}
	if saveDialog.Cancelled {
		t.Fatalf("save dialog cancelled = true, want false: %#v", saveDialog)
	}
}

func TestBuildRunOptionsParsesCancelledFileDialogResponses(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", FileDialog: []string{"folder:target-dir=@cancel"}})
	if err != nil {
		t.Fatal(err)
	}
	if len(opts.UIResponses.FileDialog) != 1 {
		t.Fatalf("file dialog responses = %#v, want 1 entry", opts.UIResponses.FileDialog)
	}
	if !opts.UIResponses.FileDialog[0].Cancelled {
		t.Fatalf("cancelled = false, want true: %#v", opts.UIResponses.FileDialog[0])
	}
}

func TestTestCommandParsesFileDialogFlags(t *testing.T) {
	a := &app{}
	root := a.rootCommand()
	cmd, _, err := root.Find([]string{"test"})
	if err != nil {
		t.Fatal(err)
	}
	if err := cmd.ParseFlags([]string{
		"--filedialog", "get-open:source-files=C:\\tmp\\a.txt",
		"--filedialog", "get-open:source-files=C:\\tmp\\b.txt",
		"--filedialog", "save-as:result-file=C:\\tmp\\out.xlsx",
		"--filedialog", "folder:target-dir=@cancel",
	}); err != nil {
		t.Fatal(err)
	}
	literals, err := cmd.Flags().GetStringArray("filedialog")
	if err != nil {
		t.Fatal(err)
	}
	parsed, err := parseFileDialogResponseLiterals(literals)
	if err != nil {
		t.Fatal(err)
	}
	if len(parsed) != 3 {
		t.Fatalf("file dialog responses = %#v, want 3 entries", parsed)
	}
	if got := parsed[0]; got.Kind != "get-open" || got.DialogID != "source_files" || !reflect.DeepEqual(got.Values, []string{"C:\\tmp\\a.txt", "C:\\tmp\\b.txt"}) || got.Cancelled {
		t.Fatalf("open dialog = %#v", got)
	}
	if got := parsed[1]; got.Kind != "save-as" || got.DialogID != "result_file" || !reflect.DeepEqual(got.Values, []string{"C:\\tmp\\out.xlsx"}) || got.Cancelled {
		t.Fatalf("save dialog = %#v", got)
	}
	if got := parsed[2]; got.Kind != "folder" || got.DialogID != "target_dir" || !got.Cancelled || len(got.Values) != 0 {
		t.Fatalf("folder dialog = %#v", got)
	}
}

func TestBuildRunOptionsRejectsInvalidFileDialogResponses(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", FileDialog: []string{"unknown:pick=C:\\tmp\\a.txt"}})
	if err == nil || !strings.Contains(err.Error(), "unsupported filedialog kind") {
		t.Fatalf("expected filedialog kind error, got %v", err)
	}
	_, err = buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", FileDialog: []string{"save-as:result=C:\\tmp\\a.txt", "save-as:result=C:\\tmp\\b.txt"}})
	if err == nil || !strings.Contains(err.Error(), "accepts only one scripted path") {
		t.Fatalf("expected single-path error, got %v", err)
	}
	_, err = buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", FileDialog: []string{"folder:target=@cancel", "folder:target=C:\\tmp"}})
	if err == nil || !strings.Contains(err.Error(), "cannot be combined") {
		t.Fatalf("expected cancel/path conflict, got %v", err)
	}
	_, err = buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", FileDialog: []string{"get-open:confirm save=C:\\tmp\\a.txt", "get-open:confirm-save=C:\\tmp\\b.txt"}})
	if err == nil || !strings.Contains(err.Error(), "collides with") {
		t.Fatalf("expected normalized collision error, got %v", err)
	}
}

func TestBuildRunOptionsPreservesInputBoxWhitespaceAndNormalizesMsgBox(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", MsgBox: []string{"confirm-save= YES "}, InputBox: []string{"customer-name=  Alice  ", "single-space= "}})
	if err != nil {
		t.Fatal(err)
	}
	if got := opts.UIResponses.MsgBox["confirm_save"]; got != "yes" {
		t.Fatalf("msgbox response = %q, want yes", got)
	}
	if got := opts.UIResponses.Input["customer_name"]; got != "  Alice  " {
		t.Fatalf("input response = %q, want preserved whitespace", got)
	}
	if got := opts.UIResponses.Input["single_space"]; got != " " {
		t.Fatalf("single-space input response = %q, want one space", got)
	}
}

func TestBuildRunOptionsRejectsNonStableDialogIDs(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", MsgBox: []string{"!!!=yes"}})
	if err == nil || !strings.Contains(err.Error(), "must contain at least one ASCII letter or digit") {
		t.Fatalf("expected invalid dialog id error, got %v", err)
	}
	_, err = buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", MsgBox: []string{"confirm save=yes", "confirm-save=no"}})
	if err == nil || !strings.Contains(err.Error(), "collides with") {
		t.Fatalf("expected normalized collision error, got %v", err)
	}
}

func TestBuildRunOptionsUsesEnvironmentRuntimeOverrideByDefault(t *testing.T) {
	t.Setenv("XLFLOW_MODE", excel.RuntimeModeAgent)
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run"})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Mode != excel.RuntimeModeHeadless {
		t.Fatalf("mode = %q, want %q operational mode", opts.Mode, excel.RuntimeModeHeadless)
	}
	if opts.RuntimeMode != excel.RuntimeModeAgent || opts.RuntimeSource != excel.RuntimeSourceEnvironment {
		t.Fatalf("runtime = (%q, %q), want (%q, %q)", opts.RuntimeMode, opts.RuntimeSource, excel.RuntimeModeAgent, excel.RuntimeSourceEnvironment)
	}
}

func TestBuildRunOptionsAllowsEmptyStringArguments(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Args: []string{"string:"}})
	if err != nil {
		t.Fatal(err)
	}
	if len(opts.Args) != 1 || opts.Args[0].Type != "string" || opts.Args[0].Value != "" {
		t.Fatalf("run args = %#v", opts.Args)
	}
}

func TestBuildRunOptionsRejectsConflictingRunModes(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Headless: true, Interactive: true})
	if err == nil || !strings.Contains(err.Error(), "--headless and --interactive") {
		t.Fatalf("expected run mode conflict error, got %v", err)
	}
}

func TestBuildRunOptionsRejectsDirectWithArgs(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Args: []string{"string:hello"}, Direct: true})
	if err == nil || !strings.Contains(err.Error(), "--direct cannot be used with --arg") {
		t.Fatalf("expected direct arg conflict, got %v", err)
	}
}

func TestRunCommandRejectsRemovedTraceFlag(t *testing.T) {
	a := &app{
		stdout:         new(bytes.Buffer),
		stderr:         new(bytes.Buffer),
		cwd:            t.TempDir(),
		stdoutTerminal: func() bool { return false },
		stderrTerminal: func() bool { return false },
	}
	root := a.rootCommand()
	root.SetArgs([]string{"run", "--trace"})
	err := root.Execute()
	if err == nil || !strings.Contains(err.Error(), "unknown flag: --trace") {
		t.Fatalf("expected unknown flag error, got %v", err)
	}
}

func TestBuildRunOptionsRejectsDirectWithDiagnostic(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Direct: true, Diagnostic: true, DiagnosticExplicit: true})
	if err == nil || !strings.Contains(err.Error(), "--gui-compile-errors") {
		t.Fatalf("expected direct diagnostic conflict, got %v", err)
	}
}

func TestBuildRunOptionsAutoDisablesDefaultDiagnosticForDirect(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Direct: true, Diagnostic: true})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Diagnostic {
		t.Fatalf("diagnostic = true, want false for default direct run: %#v", opts)
	}
	if !opts.Direct {
		t.Fatalf("direct = false, want true: %#v", opts)
	}
	if !opts.SuppressModalErrors {
		t.Fatalf("SuppressModalErrors = false, want true for default direct run: %#v", opts)
	}
}

func TestBuildRunOptionsAutoDisablesDefaultDiagnosticForFast(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Fast: true, Diagnostic: true})
	if err != nil {
		t.Fatal(err)
	}
	if !opts.Fast {
		t.Fatalf("fast = false, want true: %#v", opts)
	}
	if opts.Diagnostic {
		t.Fatalf("diagnostic = true, want false for default fast run: %#v", opts)
	}
}

func TestBuildRunOptionsAllowsExplicitFastDiagnostic(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Fast: true, Diagnostic: true, DiagnosticExplicit: true})
	if err != nil {
		t.Fatal(err)
	}
	if !opts.Fast || !opts.Diagnostic {
		t.Fatalf("unexpected fast diagnostic options: %#v", opts)
	}
}

func TestBuildRunOptionsAllowsDirectWhenGUICompileErrorsOptOutIsSet(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Direct: true, Diagnostic: true, GUICompileErrors: true})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Diagnostic {
		t.Fatalf("diagnostic = true, want false with gui compile error opt-out: %#v", opts)
	}
	if !opts.Direct {
		t.Fatalf("direct = false, want true: %#v", opts)
	}
	if opts.SuppressModalErrors {
		t.Fatalf("SuppressModalErrors = true, want false with gui error opt-out: %#v", opts)
	}
}

func TestBuildRunOptionsWithUIStreamEnablesRedactedStreamByDefault(t *testing.T) {
	cfg := config.Default()
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", UIStream: true})
	if err != nil {
		t.Fatal(err)
	}
	if !opts.UIStream.Enabled {
		t.Fatalf("UIStream.Enabled = false, want true: %#v", opts)
	}
	if !opts.UIStream.RedactInput {
		t.Fatalf("UIStream.RedactInput = false, want true: %#v", opts)
	}
	if !opts.DebugStream.Enabled {
		t.Fatalf("DebugStream.Enabled = false, want true: %#v", opts)
	}
}

func TestBuildRunOptionsWithUIStreamRejectsDirect(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Direct: true, UIStream: true})
	if err == nil || !strings.Contains(err.Error(), "--direct cannot be combined with --ui-stream") {
		t.Fatalf("expected direct ui-stream conflict, got %v", err)
	}
}

func TestBuildRunOptionsWithUIStreamRejectsFast(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Fast: true, UIStream: true})
	if err == nil || !strings.Contains(err.Error(), "--fast cannot be combined with --ui-stream") {
		t.Fatalf("expected fast ui-stream conflict, got %v", err)
	}
}

func TestBuildPushOptionsExpandsFastAndRequiresSessionForNoSave(t *testing.T) {
	opts, err := buildPushOptions("always", true, false, false, false, excel.CommandOptions{})
	if err != nil {
		t.Fatal(err)
	}
	if opts.BackupMode != "never" || !opts.ChangedOnly || !opts.Fast {
		t.Fatalf("unexpected fast push options: %#v", opts)
	}
	_, err = buildPushOptions("always", false, false, false, true, excel.CommandOptions{})
	if err == nil || !strings.Contains(err.Error(), "--no-save requires --session") {
		t.Fatalf("expected no-save session error, got %v", err)
	}
}

func TestBuildRollbackTargetRequiresExactlyOneSelector(t *testing.T) {
	if _, err := buildRollbackTarget(false, ""); err == nil {
		t.Fatal("expected selector error")
	}
	if _, err := buildRollbackTarget(true, "20260518-100000-push"); err == nil {
		t.Fatal("expected exclusive selector error")
	}
	target, err := buildRollbackTarget(true, "")
	if err != nil {
		t.Fatal(err)
	}
	if !target.Latest {
		t.Fatalf("target = %#v, want latest", target)
	}
}

func TestBackupListCommandReturnsWorkbookBackupsOnly(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(workbookPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbookPath, []byte("book"), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, err := backup.Create(dir, workbookPath, "before-push", time.Date(2026, 5, 18, 10, 0, 0, 0, time.UTC)); err != nil {
		t.Fatal(err)
	}
	corruptDir := filepath.Join(dir, ".xlflow", "backups", "corrupt")
	if err := os.MkdirAll(corruptDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(corruptDir, "metadata.json"), []byte("{"), 0o644); err != nil {
		t.Fatal(err)
	}
	legacyDir := filepath.Join(dir, ".xlflow", "backups", "legacy")
	if err := os.MkdirAll(legacyDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(legacyDir, "Module1.bas"), []byte("legacy"), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "backup", "list"})
	if err := root.Execute(); err != nil {
		t.Fatalf("backup list error = %v", err)
	}
	var got struct {
		Backups  []map[string]any `json:"backups"`
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if len(got.Backups) != 1 {
		t.Fatalf("backups = %#v, want 1", got.Backups)
	}
	if got.Backups[0]["size_bytes"] != float64(len("book")) {
		t.Fatalf("size_bytes = %#v, want %d", got.Backups[0]["size_bytes"], len("book"))
	}
	if got.Backups[0]["status"] != "valid" {
		t.Fatalf("status = %#v, want valid", got.Backups[0]["status"])
	}
	if len(got.Warnings) != 1 || got.Warnings[0]["code"] != "invalid_backup_entry" {
		t.Fatalf("warnings = %#v, want invalid_backup_entry", got.Warnings)
	}
}

func TestBackupPruneRequiresCondition(t *testing.T) {
	dir := t.TempDir()
	if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "backup", "prune"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("backup prune err=%v exit=%d", err, output.ExitCode(err))
	}
	var got output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &got); decodeErr != nil {
		t.Fatal(decodeErr)
	}
	if got.Error == nil || got.Error.Code != backup.ErrPruneArgsInvalid {
		t.Fatalf("error = %#v, want %s", got.Error, backup.ErrPruneArgsInvalid)
	}
}

func TestBackupPruneDryRunJSONDoesNotDelete(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(workbookPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbookPath, []byte("book"), 0o644); err != nil {
		t.Fatal(err)
	}
	old, err := backup.Create(dir, workbookPath, "before-push", time.Date(2026, 5, 18, 10, 0, 0, 0, time.UTC))
	if err != nil {
		t.Fatal(err)
	}
	if _, err := backup.Create(dir, workbookPath, "before-push", time.Date(2026, 5, 18, 11, 0, 0, 0, time.UTC)); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "backup", "prune", "--keep-last", "1", "--dry-run"})
	if err := root.Execute(); err != nil {
		t.Fatalf("backup prune error = %v", err)
	}
	var got struct {
		BackupPrune map[string]any `json:"backup_prune"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.BackupPrune["dry_run"] != true || got.BackupPrune["deleted"] != float64(0) {
		t.Fatalf("backup_prune = %#v", got.BackupPrune)
	}
	candidates := got.BackupPrune["candidates"].([]any)
	if len(candidates) != 1 {
		t.Fatalf("candidates = %#v, want 1", candidates)
	}
	if _, err := os.Stat(old.Directory); err != nil {
		t.Fatalf("dry-run deleted old backup: %v", err)
	}
}

func TestBackupDeleteJSONDeletesSelectedBackup(t *testing.T) {
	dir := t.TempDir()
	if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(workbookPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbookPath, []byte("book"), 0o644); err != nil {
		t.Fatal(err)
	}
	record, err := backup.Create(dir, workbookPath, "before-push", time.Date(2026, 5, 18, 10, 0, 0, 0, time.UTC))
	if err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "backup", "delete", "--backup", record.ID})
	if err := root.Execute(); err != nil {
		t.Fatalf("backup delete error = %v", err)
	}
	var got struct {
		BackupDelete map[string]any `json:"backup_delete"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.BackupDelete["id"] != record.ID || got.BackupDelete["freed_bytes"].(float64) <= float64(len("book")) {
		t.Fatalf("backup_delete = %#v", got.BackupDelete)
	}
	if _, err := os.Stat(record.Directory); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("backup directory still exists or unexpected error: %v", err)
	}
}

func TestBackupDeleteRejectsUnknownAndScopeMismatch(t *testing.T) {
	dir := t.TempDir()
	if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	bookA := filepath.Join(dir, "build", "Book.xlsm")
	bookB := filepath.Join(dir, "build", "Other.xlsm")
	if err := os.MkdirAll(filepath.Dir(bookA), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(bookA, []byte("A"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(bookB, []byte("B"), 0o644); err != nil {
		t.Fatal(err)
	}
	other, err := backup.Create(dir, bookB, "before-push", time.Now())
	if err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "backup", "delete"})
	err = root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("missing flag delete err=%v exit=%d", err, output.ExitCode(err))
	}
	var missingFlag output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &missingFlag); decodeErr != nil {
		t.Fatal(decodeErr)
	}
	if missingFlag.Error == nil || missingFlag.Error.Code != backup.ErrDeleteArgsInvalid {
		t.Fatalf("missing flag error = %#v", missingFlag.Error)
	}

	stdout.Reset()
	root = a.rootCommand()
	root.SetArgs([]string{"--json", "backup", "delete", "--backup", "missing"})
	err = root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("unknown delete err=%v exit=%d", err, output.ExitCode(err))
	}
	var missing output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &missing); decodeErr != nil {
		t.Fatal(decodeErr)
	}
	if missing.Error == nil || missing.Error.Code != backup.ErrNotFound {
		t.Fatalf("missing error = %#v", missing.Error)
	}

	stdout.Reset()
	root = a.rootCommand()
	root.SetArgs([]string{"--json", "backup", "delete", "--backup", other.ID})
	err = root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("scope delete err=%v exit=%d", err, output.ExitCode(err))
	}
	var scoped output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &scoped); decodeErr != nil {
		t.Fatal(decodeErr)
	}
	if scoped.Error == nil || scoped.Error.Code != backup.ErrDeleteScopeMismatch {
		t.Fatalf("scope error = %#v", scoped.Error)
	}
}

func TestBackupPruneHumanSummaryMentionsDryRun(t *testing.T) {
	dir := t.TempDir()
	if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(workbookPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbookPath, []byte("book"), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, err := backup.Create(dir, workbookPath, "before-push", time.Date(2026, 5, 18, 10, 0, 0, 0, time.UTC)); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}, stdoutTerminal: func() bool { return false }}
	root := a.rootCommand()
	root.SetArgs([]string{"backup", "prune", "--keep-last", "0", "--dry-run"})
	if err := root.Execute(); err != nil {
		t.Fatalf("backup prune error = %v", err)
	}
	for _, want := range []string{"Dry run:", "yes", "Candidates:", "No files were deleted."} {
		if !strings.Contains(stdout.String(), want) {
			t.Fatalf("human output missing %q:\n%s", want, stdout.String())
		}
	}
}

func TestAutomaticBackupRetentionPrunesAfterTriggeredOperation(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.Backup.Retention.Enabled = true
	cfg.Backup.Retention.MaxCount = 1
	cfg.Backup.Retention.MinKeep = 1
	cfg.Backup.Retention.MaxAgeDays = 0
	cfg.Backup.Retention.MaxTotalSizeMB = 0
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(workbookPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbookPath, []byte("book"), 0o644); err != nil {
		t.Fatal(err)
	}
	old, err := backup.Create(dir, workbookPath, "before-push", time.Date(2026, 5, 18, 10, 0, 0, 0, time.UTC))
	if err != nil {
		t.Fatal(err)
	}
	if _, err := backup.Create(dir, workbookPath, "before-push", time.Date(2026, 5, 18, 11, 0, 0, 0, time.UTC)); err != nil {
		t.Fatal(err)
	}

	env := output.New("push")
	env.Backup = map[string]any{"id": "new"}
	a := &app{cwd: dir}
	a.applyAutomaticBackupRetention(cfg, workbookPath, &env, true)

	prune, ok := env.BackupPrune.(map[string]any)
	if !ok {
		t.Fatalf("backup_prune = %#v, want map", env.BackupPrune)
	}
	if prune["automatic"] != true || prune["deleted"] != 1 {
		t.Fatalf("backup_prune = %#v", prune)
	}
	if _, err := os.Stat(old.Directory); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("old backup still exists or unexpected error: %v", err)
	}
	if len(env.Logs) == 0 || !strings.Contains(strings.Join(env.Logs, "\n"), "pruned 1 old backup") {
		t.Fatalf("logs = %#v", env.Logs)
	}
}

func TestAutomaticBackupRetentionDoesNotRunWhenNotTriggered(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.Backup.Retention.Enabled = true
	cfg.Backup.Retention.MaxCount = 0
	cfg.Backup.Retention.MaxAgeDays = 0
	cfg.Backup.Retention.MaxTotalSizeMB = 0
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(workbookPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbookPath, []byte("book"), 0o644); err != nil {
		t.Fatal(err)
	}
	record, err := backup.Create(dir, workbookPath, "before-push", time.Date(2026, 5, 18, 10, 0, 0, 0, time.UTC))
	if err != nil {
		t.Fatal(err)
	}

	env := output.New("push")
	a := &app{cwd: dir}
	a.applyAutomaticBackupRetention(cfg, workbookPath, &env, false)

	if env.BackupPrune != nil {
		t.Fatalf("backup_prune = %#v, want nil", env.BackupPrune)
	}
	if _, err := os.Stat(record.Directory); err != nil {
		t.Fatalf("backup should remain when retention is not triggered: %v", err)
	}
}

func TestAutomaticBackupRetentionFailureIsWarningOnly(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.Backup.Retention.Enabled = true
	cfg.Backup.Retention.MaxCount = 1
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	original := automaticBackupPrune
	t.Cleanup(func() { automaticBackupPrune = original })
	automaticBackupPrune = func(rootDir, workbookPath string, opts backup.PruneOptions) (backup.PruneResult, error) {
		return backup.PruneResult{Matched: 1, Failed: 1}, &backup.Error{Code: backup.ErrPruneFailed, Err: errors.New("prune boom")}
	}

	env := output.New("rollback")
	a := &app{cwd: dir}
	a.applyAutomaticBackupRetention(cfg, workbookPath, &env, true)

	if env.Status != output.StatusOK {
		t.Fatalf("status = %q, want ok", env.Status)
	}
	warnings := anySlice(env.Warnings)
	if len(warnings) == 0 {
		t.Fatalf("warnings = %#v, want backup prune warning", env.Warnings)
	}
	found := false
	for _, raw := range warnings {
		warning, _ := raw.(map[string]any)
		if warning["code"] == backup.ErrPruneFailed {
			found = true
		}
	}
	if !found {
		t.Fatalf("warnings = %#v, want %s", env.Warnings, backup.ErrPruneFailed)
	}
}

func TestAutomaticBackupRetentionReportsSkippedInvalidAndLegacyEntries(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.Backup.Retention.Enabled = true
	cfg.Backup.Retention.MaxCount = 0
	cfg.Backup.Retention.MaxAgeDays = 0
	cfg.Backup.Retention.MaxTotalSizeMB = 0
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(workbookPath), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbookPath, []byte("book"), 0o644); err != nil {
		t.Fatal(err)
	}
	invalidDir := filepath.Join(dir, ".xlflow", "backups", "invalid")
	if err := os.MkdirAll(invalidDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(invalidDir, "metadata.json"), []byte("{"), 0o644); err != nil {
		t.Fatal(err)
	}
	legacyDir := filepath.Join(dir, ".xlflow", "backups", "legacy")
	if err := os.MkdirAll(legacyDir, 0o755); err != nil {
		t.Fatal(err)
	}

	env := output.New("push")
	env.Backup = map[string]any{"id": "new"}
	a := &app{cwd: dir}
	a.applyAutomaticBackupRetention(cfg, workbookPath, &env, true)

	prune, ok := env.BackupPrune.(map[string]any)
	if !ok || prune["automatic"] != true {
		t.Fatalf("backup_prune = %#v", env.BackupPrune)
	}
	if len(prune["skipped_invalid_entries"].([]map[string]any)) != 1 {
		t.Fatalf("skipped invalid = %#v", prune["skipped_invalid_entries"])
	}
	if len(prune["skipped_legacy_entries"].([]map[string]any)) != 1 {
		t.Fatalf("skipped legacy = %#v", prune["skipped_legacy_entries"])
	}
	warnings := anySlice(env.Warnings)
	if len(warnings) != 2 {
		t.Fatalf("warnings = %#v, want invalid and legacy warnings", env.Warnings)
	}
}

func TestRollbackCommandRequiresBackupSelector(t *testing.T) {
	dir := t.TempDir()
	if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "rollback"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("rollback err=%v exit=%d", err, output.ExitCode(err))
	}
}

func createInspectCommandFixture(t *testing.T, dir string) {
	t.Helper()

	cfg := config.Default()
	cfg.Excel.Path = filepath.Join("build", "Book.xlsx")
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	buildDir := filepath.Join(dir, "build")
	if err := os.MkdirAll(buildDir, 0o755); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(buildDir, "Book.xlsx")
	f := excelize.NewFile()
	if err := f.SetSheetName("Sheet1", "Visible"); err != nil {
		t.Fatal(err)
	}
	if _, err := f.NewSheet("Hidden"); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Visible", "A1", "A1"); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Visible", "C1", "C1"); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Visible", "B2", "B2"); err != nil {
		t.Fatal(err)
	}
	styleID, err := f.NewStyle(&excelize.Style{
		Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"000000"}},
		Font: &excelize.Font{Family: "Calibri", Size: 11, Bold: true, Color: "FFFFFF"},
		Border: []excelize.Border{
			{Type: "right", Style: 1, Color: "D9D9D9"},
		},
		Alignment: &excelize.Alignment{Horizontal: "center", Vertical: "center"},
		NumFmt:    10,
	})
	if err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellStyle("Visible", "A1", "A1", styleID); err != nil {
		t.Fatal(err)
	}
	if err := f.SetRowHeight("Visible", 2, 25); err != nil {
		t.Fatal(err)
	}
	if err := f.SetColWidth("Visible", "B", "B", 20); err != nil {
		t.Fatal(err)
	}
	if err := f.SetSheetVisible("Hidden", false); err != nil {
		t.Fatal(err)
	}
	f.SetActiveSheet(0)
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	if err := f.Close(); err != nil {
		t.Fatal(err)
	}
}

func TestRunHeadlessPreflightRejectsGUIBoundariesBeforeExcel(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\n  MsgBox \"stop\"\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "run", "Main.Run", "--headless"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
}

func TestRunPushInputConflictPrecedesHeadlessGUIPreflight(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\n  MsgBox \"stop\"\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	stdout := &bytes.Buffer{}
	a := &app{cwd: dir, stdout: stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "run", "Main.Run", "--headless", "--push", "--input", "other.xlsm"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("expected argument validation before GUI preflight, got err=%v exit=%d", err, output.ExitCode(err))
	}
	if !strings.Contains(stdout.String(), "run_args_invalid") {
		t.Fatalf("expected run_args_invalid output, got %s", stdout.String())
	}
}

func TestRunHeadlessPreflightRejectsFullyQualifiedRawDialogsBeforeExcel(t *testing.T) {
	useWindowsExcelHostForTest(t)
	for _, tc := range []struct {
		name string
		expr string
	}{
		{name: "msgbox", expr: `VBA.Interaction.MsgBox("stop")`},
		{name: "inputbox", expr: `VBA.Interaction.InputBox("name?")`},
	} {
		t.Run(tc.name, func(t *testing.T) {
			dir := t.TempDir()
			cfg := config.Default()
			if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
				t.Fatal(err)
			}
			src := filepath.Join(dir, "src", "modules")
			if err := os.MkdirAll(src, 0o755); err != nil {
				t.Fatal(err)
			}
			body := "Option Explicit\nPublic Sub Run()\n  Dim value As Variant\n  value = " + tc.expr + "\nEnd Sub\n"
			if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
				t.Fatal(err)
			}

			a := &app{cwd: dir}
			root := a.rootCommand()
			root.SetArgs([]string{"--json", "run", "Main.Run", "--headless"})
			err := root.Execute()
			if err == nil || output.ExitCode(err) != output.ExitValidation {
				t.Fatalf("expected validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
			}
		})
	}
}

func TestPushRejectsTypographicQuotesBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\n  If Mid$(text, index, 1) <> “\"\" Then\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected source validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
}

func TestPushRejectsLikelyCStyleQuoteEscapesBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\n  If Mid$(text, index, 1) <> \"\\\"\" Then\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected source validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
}

func TestPushRejectsVBAProcedureSyntaxBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\nEnd Function\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected source validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
}

func TestPushRejectsMissingLineContinuationWhitespaceBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\n  Debug.Print \"hello\"_\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected source validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
}

func TestLintAndPushRejectVBAContinuationOverflowBeforeExcel(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\n  ' xlflow:disable-next-line VB015\n" +
		continuedCLILogicalLine("  Call TooMany(a0,", "      arg,", "      finalArg)\nEnd Sub\n", 25)
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	var lintStdout bytes.Buffer
	lintApp := &app{cwd: dir, stdout: &lintStdout, stderr: &bytes.Buffer{}}
	lintRoot := lintApp.rootCommand()
	lintRoot.SetArgs([]string{"--json", "lint"})
	err := lintRoot.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected lint validation failure, got err=%v exit=%d", err, output.ExitCode(err))
	}
	var lintResult struct {
		Issues []struct {
			Code       string `json:"code"`
			File       string `json:"file"`
			Line       int    `json:"line"`
			Kind       string `json:"kind"`
			Symbol     string `json:"symbol"`
			Message    string `json:"message"`
			Suggestion string `json:"suggestion"`
		} `json:"issues"`
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(lintStdout.Bytes(), &lintResult); err != nil {
		t.Fatal(err)
	}
	if len(lintResult.Issues) != 1 {
		t.Fatalf("expected one lint issue, got %+v", lintResult)
	}
	issue := lintResult.Issues[0]
	if issue.Code != "VB015" || issue.File != "src/modules/Main.bas" || issue.Line != 5 || issue.Kind != "procedure_call" || issue.Symbol != "TooMany" || !strings.Contains(issue.Message, "uses 25 continuation lines") || issue.Suggestion == "" {
		t.Fatalf("unexpected VB015 lint issue: %+v", issue)
	}
	if !hasCLIWarning(lintResult.Warnings, "unsupported_inline_suppression_rule", "VB015") {
		t.Fatalf("expected unsupported inline suppression warning, got %+v", lintResult.Warnings)
	}

	var pushStdout bytes.Buffer
	pushApp := &app{cwd: dir, stdout: &pushStdout, stderr: &bytes.Buffer{}}
	pushRoot := pushApp.rootCommand()
	pushRoot.SetArgs([]string{"--json", "push"})
	err = pushRoot.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected push validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
	var pushResult struct {
		Status string `json:"status"`
		Error  struct {
			Code  string `json:"code"`
			Phase string `json:"phase"`
		} `json:"error"`
		Issues []struct {
			Code string `json:"code"`
			Line int    `json:"line"`
		} `json:"issues"`
	}
	if err := json.Unmarshal(pushStdout.Bytes(), &pushResult); err != nil {
		t.Fatal(err)
	}
	if pushResult.Status != output.StatusFailed || pushResult.Error.Code != "lint_failed" || pushResult.Error.Phase != "preflight" || len(pushResult.Issues) != 1 || pushResult.Issues[0].Code != "VB015" || pushResult.Issues[0].Line != 5 {
		t.Fatalf("unexpected push preflight result: %+v", pushResult)
	}
}

func TestLintAndPushPropagateTargetedBlockMetadata(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\n    If ready Then\n        Range(\"A1\").Value = 1\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	type parserRecoveryIssue struct {
		Code          string `json:"code"`
		Kind          string `json:"kind"`
		ParserNode    string `json:"parser_node"`
		ParserToken   string `json:"parser_token"`
		Context       string `json:"context"`
		BlockKind     string `json:"block_kind"`
		Closer        string `json:"expected_closer"`
		OpeningLine   int    `json:"opening_line"`
		OpeningColumn int    `json:"opening_column"`
	}
	findRecovery := func(issues []parserRecoveryIssue) (parserRecoveryIssue, bool) {
		for _, issue := range issues {
			if issue.Code == "VB014" {
				return issue, true
			}
		}
		return parserRecoveryIssue{}, false
	}
	assertRecovery := func(t *testing.T, issue parserRecoveryIssue) {
		t.Helper()
		if issue.Kind != "parser_recovery" || issue.BlockKind != "if" || issue.Closer != "End If" || issue.OpeningLine != 4 || issue.OpeningColumn != 5 {
			t.Fatalf("unexpected VB014 metadata: %+v", issue)
		}
		if issue.ParserNode == "" && (issue.ParserToken != "" || issue.Context != "") {
			t.Fatalf("unassociated parser recovery metadata should be omitted together: %+v", issue)
		}
	}

	var lintStdout bytes.Buffer
	lintApp := &app{cwd: dir, stdout: &lintStdout, stderr: &bytes.Buffer{}}
	lintRoot := lintApp.rootCommand()
	lintRoot.SetArgs([]string{"--json", "lint"})
	err := lintRoot.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected lint validation failure, got err=%v exit=%d", err, output.ExitCode(err))
	}
	var lintResult struct {
		Issues []parserRecoveryIssue `json:"issues"`
	}
	if err := json.Unmarshal(lintStdout.Bytes(), &lintResult); err != nil {
		t.Fatal(err)
	}
	issue, ok := findRecovery(lintResult.Issues)
	if !ok {
		t.Fatalf("VB014 missing from lint JSON: %+v", lintResult)
	}
	assertRecovery(t, issue)

	var pushStdout bytes.Buffer
	pushApp := &app{cwd: dir, stdout: &pushStdout, stderr: &bytes.Buffer{}}
	pushRoot := pushApp.rootCommand()
	pushRoot.SetArgs([]string{"--json", "push"})
	err = pushRoot.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected push preflight failure, got err=%v exit=%d", err, output.ExitCode(err))
	}
	var pushResult struct {
		Error struct {
			Code  string `json:"code"`
			Phase string `json:"phase"`
		} `json:"error"`
		Issues []parserRecoveryIssue `json:"issues"`
	}
	if err := json.Unmarshal(pushStdout.Bytes(), &pushResult); err != nil {
		t.Fatal(err)
	}
	if pushResult.Error.Code != "lint_failed" || pushResult.Error.Phase != "preflight" {
		t.Fatalf("unexpected push preflight result: %+v", pushResult)
	}
	issue, ok = findRecovery(pushResult.Issues)
	if !ok {
		t.Fatalf("VB014 missing from push preflight JSON: %+v", pushResult)
	}
	assertRecovery(t, issue)
}

func TestPushDoesNotSuppressBlockingLintDiagnosticsInline(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\n  ' xlflow:disable-next-line VB008\n  Debug.Print “bad quote”\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected source validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
	var got struct {
		Issues []struct {
			Code string `json:"code"`
		} `json:"issues"`
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if len(got.Issues) != 1 || got.Issues[0].Code != "VB008" {
		t.Fatalf("expected unsuppressed VB008 issue, got issues=%+v output=%s", got.Issues, stdout.String())
	}
	if !hasCLIWarning(got.Warnings, "unsupported_inline_suppression_rule", "VB008") {
		t.Fatalf("expected unsupported suppression warning, got %+v", got.Warnings)
	}
}

func TestPushDoesNotSuppressBlockingAnalyzeDiagnosticsInline(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\n  Dim ws As Worksheet\n  Set ws = ThisWorkbook.Worksheets(1)\n  ' xlflow:disable-next-line VBA104\n  ws.DisplayGridlines = False\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected source validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
	var got struct {
		Analysis []struct {
			Code string `json:"code"`
		} `json:"analysis"`
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if len(got.Analysis) != 1 || got.Analysis[0].Code != "VBA104" {
		t.Fatalf("expected unsuppressed VBA104 finding, got analysis=%+v output=%s", got.Analysis, stdout.String())
	}
	if !hasCLIWarning(got.Warnings, "unsupported_inline_suppression_rule", "VBA104") {
		t.Fatalf("expected unsupported suppression warning, got %+v", got.Warnings)
	}
}

func TestAnalyzeCommandOutcome(t *testing.T) {
	cases := []struct {
		name, body, outcome, errorCode, message, plain string
		exit                                           int
	}{
		{
			name:    "clean",
			body:    "Option Explicit\nPublic Sub Run()\n  Debug.Print \"hello\"\nEnd Sub\n",
			outcome: "clean", plain: "No analysis findings found.", exit: output.ExitSuccess,
		},
		{
			name:    "warning",
			body:    "Option Explicit\nPublic Sub Run()\n  On Error Resume Next\n  Debug.Print \"one\"\n  Debug.Print \"two\"\n  On Error GoTo 0\nEnd Sub\n",
			outcome: "findings", plain: "VBA214", exit: output.ExitSuccess,
		},
		{
			name:    "blocking",
			body:    "Option Explicit\nPublic Sub Run()\n  Dim ws As Worksheet\n  Set ws = ThisWorkbook.Worksheets(1)\n  ws.DisplayGridlines = False\nEnd Sub\n",
			outcome: "blocking_findings", errorCode: "analyze_failed",
			message: "analysis finding(s) found", plain: "VBA104", exit: output.ExitValidation,
		},
		{
			name: "missing config", errorCode: "config_error", exit: output.ExitConfig,
		},
		{
			name: "invalid source encoding", body: "\xff",
			errorCode: "source_encoding_invalid", exit: output.ExitValidation,
		},
		{
			name:      "parser failure",
			body:      "Option Explicit\nPublic Function Broken(ByVal value As String\nEnd Function\n",
			errorCode: "analyze_failed", message: "VBA parser reported errors or missing nodes", exit: output.ExitEnvironment,
		},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			var dir string
			if tc.body == "" {
				dir = t.TempDir()
			} else {
				dir = writeCLIInlineSuppressionProject(t, "analyze", tc.body)
			}
			run := func(args ...string) string {
				t.Helper()
				var stdout bytes.Buffer
				a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}, stdoutTerminal: func() bool { return false }}
				root := a.rootCommand()
				root.SetArgs(args)
				if err := root.Execute(); output.ExitCode(err) != tc.exit {
					t.Fatalf("analyze exit = %d, want %d (%v)\n%s", output.ExitCode(err), tc.exit, err, stdout.String())
				}
				return stdout.String()
			}
			raw := run("analyze", "--json")
			var got struct {
				Status   string            `json:"status"`
				Command  string            `json:"command"`
				Error    *output.Error     `json:"error"`
				Analysis []analyze.Finding `json:"analysis"`
				Outcome  json.RawMessage   `json:"analysis_outcome"`
			}
			if err := json.Unmarshal([]byte(raw), &got); err != nil {
				t.Fatalf("decode analyze JSON: %v\n%s", err, raw)
			}
			if got.Command != "analyze" {
				t.Fatalf("command = %q, want analyze", got.Command)
			}
			if tc.errorCode == "" {
				if got.Status != output.StatusOK || got.Error != nil {
					t.Fatalf("expected status ok and null error\n%s", raw)
				}
			} else if got.Status != output.StatusFailed || got.Error == nil || got.Error.Code != tc.errorCode || !strings.Contains(got.Error.Message, tc.message) {
				t.Fatalf("expected status failed and error %s containing %q\n%s", tc.errorCode, tc.message, raw)
			}
			if tc.outcome == "" {
				if got.Outcome != nil {
					t.Fatalf("failure returned analysis_outcome\n%s", raw)
				}
			} else if string(got.Outcome) != fmt.Sprintf("%q", tc.outcome) {
				t.Fatalf("analysis_outcome = %s, want %q", got.Outcome, tc.outcome)
			}
			hasFindings := tc.outcome == "findings" || tc.outcome == "blocking_findings"
			if (len(got.Analysis) > 0) != hasFindings || hasBlockingAnalysisFindings(got.Analysis) != (tc.outcome == "blocking_findings") {
				t.Fatalf("unexpected analysis for outcome %q\n%s", tc.outcome, raw)
			}
			if tc.plain != "" {
				plain := run("analyze")
				if !strings.Contains(plain, tc.plain) || strings.Contains(plain, "analysis_outcome") {
					t.Fatalf("expected text containing %q without analysis_outcome\n%s", tc.plain, plain)
				}
			}
		})
	}
}

func TestPushCommandReturnsValidationForBlockingAnalysisFindings(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\n  Dim ws As Worksheet\n  Set ws = ThisWorkbook.Worksheets(1)\n  With ws\n    .DisplayGridlines = False\n  End With\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "push"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected source validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
	if bytes.Contains(stdout.Bytes(), []byte(`"analysis_outcome"`)) {
		t.Fatalf("push must omit analysis_outcome\n%s", stdout.String())
	}
}

func TestSourcePreflightBlocksCompileEquivalentSemanticFindings(t *testing.T) {
	useWindowsExcelHostForTest(t)
	cases := []struct {
		name          string
		body          string
		code          string
		projectToLint bool
		path          string
	}{
		{
			name: "scalar-set",
			body: `Attribute VB_Name = "Main"
Option Explicit
Public Sub Run()
  Dim value As Long
  Set value = 1
End Sub
`,
			code:          "VB037",
			projectToLint: true,
		},
		{
			name: "argument-binding",
			body: `Attribute VB_Name = "Main"
Option Explicit
Public Function AddTwo(ByVal first As Long, ByVal second As Long) As Long
  AddTwo = first + second
End Function
Public Sub Run()
  Dim result As Long
  result = AddTwo(1)
End Sub
`,
			code:          "VB045",
			projectToLint: true,
		},
		{
			name: "duplicate-declaration",
			body: `Attribute VB_Name = "Main"
Option Explicit
Public Sub Run()
  Dim value As Long
  Dim VALUE As String
End Sub
`,
			code:          "VB046",
			projectToLint: true,
		},
		{
			name: "invalid-declaration-placement",
			body: `Attribute VB_Name = "Main"
Option Explicit
Public Sub Run()
End Sub
Private lateValue As Long
`,
			code:          "VB047",
			projectToLint: true,
		},
		{
			name: "procedure-signature",
			body: `Attribute VB_Name = "Main"
Option Explicit
Public Sub Bad(Optional first As Long = 1, ByVal required As Long)
End Sub
`,
			code:          "VB048",
			projectToLint: true,
		},
		{
			name: "property-signature",
			body: `Public Property Get Value() As String
End Property
Public Property Let Value(ByVal value As Long)
End Property
`,
			code:          "VB049",
			projectToLint: true,
			path:          filepath.Join("src", "classes", "Thing.cls"),
		},
		{
			name: "byref-type-mismatch",
			body: `Attribute VB_Name = "Main"
Option Explicit
Public Sub MutateLong(ByRef value As Long)
End Sub
Public Sub Run()
  Dim value As String
  MutateLong value
End Sub
`,
			code: "VBA228",
		},
	}
	for _, tc := range cases {
		for _, command := range []string{"push", "run"} {
			t.Run(tc.name+"/"+command, func(t *testing.T) {
				dir := t.TempDir()
				if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
					t.Fatal(err)
				}
				relativePath := tc.path
				if relativePath == "" {
					relativePath = filepath.Join("src", "modules", "Main.bas")
				}
				filePath := filepath.Join(dir, relativePath)
				if err := os.MkdirAll(filepath.Dir(filePath), 0o755); err != nil {
					t.Fatal(err)
				}
				if err := os.WriteFile(filePath, []byte(tc.body), 0o644); err != nil {
					t.Fatal(err)
				}

				var stdout bytes.Buffer
				a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}}
				root := a.rootCommand()
				args := []string{"--json", command}
				if command == "run" {
					args = append(args, "Main.Run", "--interactive")
				}
				root.SetArgs(args)
				err := root.Execute()
				if err == nil || output.ExitCode(err) != output.ExitValidation {
					t.Fatalf("expected compile-equivalent preflight failure, got err=%v exit=%d output=%s", err, output.ExitCode(err), stdout.String())
				}
				var got struct {
					Error struct {
						Code  string `json:"code"`
						Phase string `json:"phase"`
					} `json:"error"`
					Issues []struct {
						Code string `json:"code"`
					} `json:"issues"`
					Analysis []struct {
						Code string `json:"code"`
					} `json:"analysis"`
				}
				if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
					t.Fatal(err)
				}
				if tc.projectToLint {
					if got.Error.Code != "lint_failed" || got.Error.Phase != "preflight" || len(got.Issues) != 1 || got.Issues[0].Code != tc.code {
						t.Fatalf("expected projected %s lint blocker, got %+v output=%s", tc.code, got, stdout.String())
					}
					return
				}
				if got.Error.Code != "analyze_failed" || got.Error.Phase != "preflight" || len(got.Analysis) != 1 || got.Analysis[0].Code != tc.code {
					t.Fatalf("expected %s analysis blocker, got %+v output=%s", tc.code, got, stdout.String())
				}
			})
		}
	}
}

func TestRunCommandReturnsValidationForBlockingAnalysisFindings(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(src, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\n  Dim ws As Worksheet\n  Set ws = ThisWorkbook.Worksheets(1)\n  ws.DisplayGridlines = False\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(src, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "run", "Main.Run", "--interactive"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitValidation {
		t.Fatalf("expected run preflight validation failure before Excel, got err=%v exit=%d", err, output.ExitCode(err))
	}
}

func TestRunCommandRejectsDiagnosticAndGUICompileErrorsTogether(t *testing.T) {
	useWindowsExcelHostForTest(t)
	dir := t.TempDir()
	cfg := config.Default()
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "run", "Main.Run", "--diagnostic", "--gui-compile-errors"})
	err := root.Execute()
	if err == nil || output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("expected run flag conflict, got err=%v exit=%d", err, output.ExitCode(err))
	}
	if !strings.Contains(err.Error(), "--gui-compile-errors") {
		t.Fatalf("error = %v, want gui compile error conflict", err)
	}
}

func TestBuildRunDiagnosticPreservesExistingScriptDiagnostic(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	a := &app{cwd: dir}
	env := output.Failure("run", output.Error{Code: "macro_failed", Message: "runtime modal", Source: "Main", Number: 438, Line: 12, Phase: "invoke_macro"})
	env.RunDiagnostic = map[string]any{
		"kind":     "runtime",
		"message":  []string{"Run-time error '438':", "Object doesn't support this property or method."},
		"dialog":   map[string]any{"title": "Microsoft Visual Basic"},
		"location": map[string]any{"module": "Main", "line": 12},
	}

	diag := a.buildRunDiagnostic(context.Background(), cfg, env)
	if got := cliObjectMap(diag["dialog"]); got["title"] != "Microsoft Visual Basic" {
		t.Fatalf("dialog metadata was not preserved: %#v", diag)
	}
	if got := cliObjectMap(diag["location"]); got["module"] != "Main" {
		t.Fatalf("location metadata was not preserved: %#v", diag)
	}
	if got := diag["kind"]; got != "runtime" {
		t.Fatalf("kind = %#v, want runtime", got)
	}
	if got := diag["likely_cause"]; got == nil || got == "" {
		t.Fatalf("likely_cause was not populated: %#v", diag)
	}
}

func TestBuildRunDiagnosticBackfillsBlankScriptLocation(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	a := &app{cwd: dir}
	env := output.Failure("run", output.Error{Code: "macro_failed", Message: "runtime modal", Source: "Main", Number: 438, Line: 12, Phase: "invoke_macro"})
	env.RunDiagnostic = map[string]any{
		"kind":     "runtime",
		"message":  []string{"Run-time error '438':", "Object doesn't support this property or method."},
		"dialog":   map[string]any{"title": "Microsoft Visual Basic"},
		"location": map[string]any{"module": "", "line": 0},
	}

	diag := a.buildRunDiagnostic(context.Background(), cfg, env)
	location := cliObjectMap(diag["location"])
	if got := location["module"]; got != "Main" {
		t.Fatalf("module = %#v, want Main: %#v", got, diag)
	}
	if got := location["line"]; got != 12 {
		t.Fatalf("line = %#v, want 12: %#v", got, diag)
	}
}

func TestBuildRunDiagnosticSuggestsPushWhenSourceIsNewer(t *testing.T) {
	dir := t.TempDir()
	createStatusCommandFixture(t, dir)
	cfg, err := config.Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	srcFile := filepath.Join(dir, "src", "modules", "Main.bas")
	if err := os.WriteFile(srcFile, []byte("Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	wbInfo, err := os.Stat(workbookPath)
	if err != nil {
		t.Fatal(err)
	}
	later := wbInfo.ModTime().Add(time.Minute)
	if err := os.Chtimes(srcFile, later, later); err != nil {
		t.Fatal(err)
	}

	a := &app{cwd: dir}
	env := output.Failure("run", output.Error{Code: "macro_failed", Message: "macro not available", Source: "Sheet1", Number: 1004, Phase: "invoke_macro"})
	diag := a.buildRunDiagnostic(context.Background(), cfg, env)

	if got := fmt.Sprint(diag["likely_cause"]); !strings.Contains(got, "not have been pushed") {
		t.Fatalf("likely_cause = %q, want unpushed source guidance: %#v", got, diag)
	}
	if got := fmt.Sprint(diag["suggestion"]); !strings.Contains(got, "xlflow run --push") {
		t.Fatalf("suggestion = %q, want run --push guidance: %#v", got, diag)
	}
	sourceState := cliObjectMap(diag["source_state"])
	if sourceState["src_newer_than_workbook"] != true {
		t.Fatalf("source_state = %#v, want src_newer_than_workbook=true", sourceState)
	}
}

func TestBuildRunOptionsRejectsMalformedTypedArguments(t *testing.T) {
	cfg := config.Default()
	tests := []struct {
		literal string
		wantErr string
	}{
		{"int:not-a-number", "int values must parse"},
		{"bool:maybe", "bool values must be true or false"},
		{"hello", "expected type:value"},
		{"float:3.14", "unsupported --arg type prefix"},
		{"double:not-a-number", "double values must parse"},
		{"double:NaN", "double values must parse"},
		{"double:Inf", "double values must parse"},
		{"double:", "double values cannot be empty"},
		{"int:", "int values cannot be empty"},
		{"bool:", "bool values cannot be empty"},
	}
	for _, tt := range tests {
		t.Run(tt.literal, func(t *testing.T) {
			_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", Args: []string{tt.literal}})
			if err == nil {
				t.Fatalf("expected %q to fail", tt.literal)
			}
			if !strings.Contains(err.Error(), tt.wantErr) {
				t.Fatalf("error = %v, want substring %q", err, tt.wantErr)
			}
		})
	}
}

func TestBuildRunOptionsRejectsMalformedUIResponses(t *testing.T) {
	cfg := config.Default()
	_, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", MsgBox: []string{"missing-delimiter"}})
	if err == nil || !strings.Contains(err.Error(), "expected id=value") {
		t.Fatalf("expected malformed msgbox response error, got %v", err)
	}
	_, err = buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", MsgBox: []string{"confirm-save=maybe"}})
	if err == nil || !strings.Contains(err.Error(), "unsupported msgbox result") {
		t.Fatalf("expected unsupported msgbox result error, got %v", err)
	}
	_, err = buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", MsgBox: []string{"confirm-save=yes", "confirm-save=no"}})
	if err == nil || !strings.Contains(err.Error(), "duplicate dialog id") {
		t.Fatalf("expected duplicate dialog id error, got %v", err)
	}
	_, err = buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", InputBox: []string{"customer name=John", "customer-name=Jane"}})
	if err == nil || !strings.Contains(err.Error(), "collides with") {
		t.Fatalf("expected normalized inputbox collision error, got %v", err)
	}
}

func TestBuildRunOptionsPreservesCommandStderr(t *testing.T) {
	cfg := config.Default()
	stderr := bytes.Buffer{}
	opts, err := buildRunOptionsForTest(cfg, runOptionsInput{Macro: "Main.Run", CommandOptions: excel.CommandOptions{Stderr: &stderr}})
	if err != nil {
		t.Fatal(err)
	}
	if opts.Keepalive.Stderr != &stderr {
		t.Fatalf("command stderr = %#v, want %p", opts.Keepalive.Stderr, &stderr)
	}
}

func TestFilterAnalysisFindingsKeepsLegacyTraceFindings(t *testing.T) {
	findings := []analyze.Finding{
		{Code: "VBA104", Severity: "error"},
		{Code: "VBA105", Severity: "error"},
		{Code: "VBA106", Severity: "error"},
	}

	filtered := filterAnalysisFindings(findings, nil)
	if len(filtered) != len(findings) {
		t.Fatalf("expected findings to remain unchanged, got %+v", filtered)
	}
}
func TestRootCommandIncludesStatusCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"status"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "status" {
		t.Fatalf("expected status command, got %#v", cmd)
	}
}

func TestStatusJSONBaseline(t *testing.T) {
	dir := t.TempDir()
	createStatusCommandFixture(t, dir)

	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "status"})

	if err := root.Execute(); err != nil {
		t.Fatalf("status command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Status  string         `json:"status"`
		Command string         `json:"command"`
		Project map[string]any `json:"project"`
		Session map[string]any `json:"session"`
		State   map[string]any `json:"state"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Status != output.StatusOK {
		t.Fatalf("status = %q, want %q", got.Status, output.StatusOK)
	}
	if got.Command != "status" {
		t.Fatalf("command = %q, want status", got.Command)
	}
	if got.Project == nil {
		t.Fatal("expected project in JSON envelope")
	}
	if got.Project["root"] == nil {
		t.Fatal("expected project.root in JSON envelope")
	}
	if got.Project["workbook_path"] == nil {
		t.Fatal("expected project.workbook_path in JSON envelope")
	}
	if got.State == nil {
		t.Fatal("expected state in JSON envelope")
	}
	if got.State["src_newer_than_workbook"] == nil {
		t.Fatal("expected state.src_newer_than_workbook in JSON envelope")
	}
	if got.Session == nil {
		t.Fatal("expected session in JSON envelope")
	}
}

func TestStatusJSONSourceNewerThanWorkbook(t *testing.T) {
	dir := t.TempDir()
	createStatusCommandFixture(t, dir)

	srcDir := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(srcDir, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\nEnd Sub\n"
	srcFile := filepath.Join(srcDir, "Main.bas")
	if err := os.WriteFile(srcFile, []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	workbookPath := filepath.Join(dir, "build", "Book.xlsm")
	wbInfo, err := os.Stat(workbookPath)
	if err != nil {
		t.Fatal(err)
	}
	wbMtime := wbInfo.ModTime()
	sourceLater := wbMtime.Add(time.Minute)
	if err := os.Chtimes(srcFile, sourceLater, sourceLater); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "status"})

	if err := root.Execute(); err != nil {
		t.Fatalf("status command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		State    map[string]any   `json:"state"`
		Warnings []map[string]any `json:"warnings"`
		Hints    []map[string]any `json:"hints"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.State == nil {
		t.Fatal("expected state in JSON envelope")
	}
	srcNewer, ok := got.State["src_newer_than_workbook"].(bool)
	if !ok || !srcNewer {
		t.Fatalf("expected src_newer_than_workbook=true, got %v", got.State["src_newer_than_workbook"])
	}
	if got.State["latest_source_modified_at"] == nil || got.State["latest_source_modified_at"].(string) == "" {
		t.Fatal("expected latest_source_modified_at in state")
	}

	foundSourceNewerWarning := false
	for _, w := range got.Warnings {
		if code, _ := w["code"].(string); code == "source_newer_than_workbook" {
			foundSourceNewerWarning = true
			break
		}
	}
	if !foundSourceNewerWarning {
		t.Fatalf("expected source_newer_than_workbook warning in envelope: %s", stdout.String())
	}

	foundPushHint := false
	for _, h := range got.Hints {
		if code, _ := h["code"].(string); code == "push_source" {
			foundPushHint = true
			break
		}
	}
	if !foundPushHint {
		t.Fatalf("expected push_source hint in envelope: %s", stdout.String())
	}
}

func createStatusCommandFixture(t *testing.T, dir string) {
	t.Helper()

	cfg := config.Default()
	cfg.Excel.Path = filepath.Join("build", "Book.xlsm")
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}

	buildDir := filepath.Join(dir, "build")
	if err := os.MkdirAll(buildDir, 0o755); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(buildDir, "Book.xlsm")
	f := excelize.NewFile()
	if err := f.SetSheetName("Sheet1", "Data"); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Data", "A1", "hello"); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	if err := f.Close(); err != nil {
		t.Fatal(err)
	}

	srcModules := filepath.Join(dir, "src", "modules")
	srcClasses := filepath.Join(dir, "src", "classes")
	srcForms := filepath.Join(dir, "src", "forms")
	srcWorkbook := filepath.Join(dir, "src", "workbook")
	for _, d := range []string{srcModules, srcClasses, srcForms, srcWorkbook} {
		if err := os.MkdirAll(d, 0o755); err != nil {
			t.Fatal(err)
		}
	}
}

func TestStatusJSONSessionFieldShape(t *testing.T) {
	dir := t.TempDir()
	createStatusCommandFixture(t, dir)

	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "status"})

	if err := root.Execute(); err != nil {
		t.Fatalf("status command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Session map[string]any `json:"session"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}
	if got.Session == nil {
		t.Fatal("expected session in JSON envelope")
	}
	if hostOS() != "windows" {
		if got.Session["unprobed"] != true {
			t.Fatal("local session must be explicitly unprobed")
		}
		for _, field := range []string{"running", "workbook_open", "metadata"} {
			value, exists := got.Session[field]
			if !exists || value != nil {
				t.Fatalf("unprobed session.%s must be present and null: %#v", field, got.Session)
			}
		}
		return
	}

	if got.Session["running"] == nil {
		t.Fatal("expected session.running in status JSON (must match session status contract)")
	}
	running, ok := got.Session["running"].(bool)
	if !ok {
		t.Fatalf("session.running must be bool, got %T: %v", got.Session["running"], got.Session["running"])
	}
	if running {
		t.Log("session.running=true is valid when a real session is active")
	}

	if got.Session["workbook_open"] == nil {
		t.Fatal("expected session.workbook_open in status JSON (must match session status contract)")
	}
	wbOpen, ok := got.Session["workbook_open"].(bool)
	if !ok {
		t.Fatalf("session.workbook_open must be bool, got %T: %v", got.Session["workbook_open"], got.Session["workbook_open"])
	}
	if wbOpen {
		t.Log("session.workbook_open=true is valid when a real session is active")
	}

	if _, ok := got.Session["metadata"]; !ok {
		t.Fatal("expected session.metadata key in status JSON (must match session status contract)")
	}
}

func TestStatusWarningsExcludeInspectSpecificMessages(t *testing.T) {
	dir := t.TempDir()
	createStatusCommandFixture(t, dir)

	srcDir := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(srcDir, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Option Explicit\nPublic Sub Run()\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(srcDir, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	var stdout bytes.Buffer
	a := &app{
		cwd:    dir,
		stdout: &stdout,
		stderr: &bytes.Buffer{},
	}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "status"})

	if err := root.Execute(); err != nil {
		t.Fatalf("status command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Warnings []map[string]any `json:"warnings"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatal(err)
	}

	forbiddenCodes := map[string]bool{
		"command_reads_saved_file": true,
	}
	for _, w := range got.Warnings {
		code, _ := w["code"].(string)
		if forbiddenCodes[code] {
			t.Fatalf("status output must not contain inspect-specific warning %q: have %+v", code, w)
		}
		if code == "live_session_dirty" {
			msg, _ := w["message"].(string)
			if strings.Contains(msg, "inspect") || strings.Contains(msg, "inspected") {
				t.Fatalf("status output must not contain inspect-specific wording in live_session_dirty: %s", msg)
			}
		}
	}
}

func TestBuildStatusWarningsAndHintsProducesStatusSpecificCodes(t *testing.T) {
	session := map[string]any{
		"active":        true,
		"save_required": true,
	}
	state := map[string]any{
		"src_newer_than_workbook":      true,
		"live_session_newer_than_disk": true,
	}

	warnings, hints := buildStatusWarningsAndHints(session, state)

	expectedWarnings := map[string]bool{
		"session_dirty":                false,
		"source_newer_than_workbook":   false,
		"live_session_newer_than_disk": false,
	}
	for _, w := range warnings {
		code, _ := w["code"].(string)
		if _, expected := expectedWarnings[code]; expected {
			expectedWarnings[code] = true
		}
	}
	for code, found := range expectedWarnings {
		if !found {
			t.Errorf("expected warning %q not found in %v", code, warnings)
		}
	}

	expectedHints := map[string]bool{
		"save_session":     false,
		"push_source":      false,
		"save_before_push": false,
	}
	for _, h := range hints {
		code, _ := h["code"].(string)
		if _, expected := expectedHints[code]; expected {
			expectedHints[code] = true
		}
	}
	for code, found := range expectedHints {
		if !found {
			t.Errorf("expected hint %q not found in %v", code, hints)
		}
	}
}

func TestBuildStatusStateBaselineDefaults(t *testing.T) {
	root := t.TempDir()
	cfg := config.Default()
	cfg.Excel.Path = filepath.Join("build", "Book.xlsm")

	state := buildStatusState(root, cfg, filepath.Join(root, "build", "Book.xlsm"))

	if v, ok := state["workbook_saved"]; !ok {
		t.Error("workbook_saved missing from baseline state")
	} else if !v.(bool) {
		t.Error("workbook_saved default should be true")
	}

	if v, ok := state["src_newer_than_workbook"]; !ok {
		t.Error("src_newer_than_workbook missing from baseline state")
	} else if v.(bool) {
		t.Error("src_newer_than_workbook default should be false")
	}

	if v, ok := state["live_session_newer_than_disk"]; !ok {
		t.Error("live_session_newer_than_disk missing from baseline state")
	} else if v.(bool) {
		t.Error("live_session_newer_than_disk default should be false")
	}

	if v, ok := state["source_of_truth"]; !ok {
		t.Error("source_of_truth missing from baseline state")
	} else if v.(string) != "saved_workbook" {
		t.Errorf("source_of_truth default should be saved_workbook, got %v", v)
	}
}

func TestStatusWorkbookSavedDerivesFromSaveRequired(t *testing.T) {
	tests := []struct {
		name      string
		session   map[string]any
		wantSaved bool
	}{
		{
			name: "save_required true, dirty absent",
			session: map[string]any{
				"active":        true,
				"save_required": true,
			},
			wantSaved: false,
		},
		{
			name: "save_required false, dirty absent",
			session: map[string]any{
				"active":        true,
				"save_required": false,
			},
			wantSaved: true,
		},
		{
			name: "save_required true and dirty true",
			session: map[string]any{
				"active":        true,
				"save_required": true,
				"dirty":         true,
			},
			wantSaved: false,
		},
		{
			name: "save_required false and dirty false",
			session: map[string]any{
				"active":        true,
				"save_required": false,
				"dirty":         false,
			},
			wantSaved: true,
		},
		{
			name: "save_required true but session not active",
			session: map[string]any{
				"active":        false,
				"save_required": true,
				"dirty":         true,
			},
			wantSaved: true,
		},
	}

	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			active := boolValueForCLI(tt.session, "active")
			saved := true
			if active {
				saved = !boolValueForCLI(tt.session, "save_required")
			}
			if saved != tt.wantSaved {
				t.Errorf("workbook_saved = %v, want %v (save_required=%v, dirty=%v, active=%v)",
					saved, tt.wantSaved,
					boolValueForCLI(tt.session, "save_required"),
					boolValueForCLI(tt.session, "dirty"),
					active)
			}
		})
	}
}

func TestBuildStatusWarningsAndHintsSaveRequiredDirtyAbsent(t *testing.T) {
	session := map[string]any{
		"active":        true,
		"save_required": true,
	}
	state := map[string]any{
		"src_newer_than_workbook":      false,
		"live_session_newer_than_disk": true,
	}

	warnings, hints := buildStatusWarningsAndHints(session, state)

	foundDirty := false
	for _, w := range warnings {
		if code, _ := w["code"].(string); code == "session_dirty" {
			foundDirty = true
			break
		}
	}
	if !foundDirty {
		t.Fatal("expected session_dirty warning when save_required=true (buildStatusWarningsAndHints must check save_required)")
	}

	foundSave := false
	for _, h := range hints {
		if code, _ := h["code"].(string); code == "save_session" {
			foundSave = true
			break
		}
	}
	if !foundSave {
		t.Fatal("expected save_session hint when save_required=true")
	}
}

func TestBuildStatusSessionBaselineStableFields(t *testing.T) {
	if runtime.GOOS == "windows" {
		t.Skip("on Windows, buildStatusSession calls the probe; baseline only reached on non-Windows")
	}

	a := &app{cwd: t.TempDir()}
	cfg := config.Default()

	session := a.buildStatusSession(cfg, filepath.Join("path", "to", "workbook.xlsm"))

	if _, ok := session["running"]; !ok {
		t.Error("baseline session must include 'running' field for stable JSON schema on all platforms")
	}
	if _, ok := session["workbook_open"]; !ok {
		t.Error("baseline session must include 'workbook_open' field for stable JSON schema on all platforms")
	}
	if _, ok := session["metadata"]; !ok {
		t.Error("baseline session must include 'metadata' field for stable JSON schema on all platforms")
	}
}

func TestRootCommandIncludesProcessCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"process"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "process" {
		t.Fatalf("expected process command, got %#v", cmd)
	}
}

func TestRootCommandIncludesProcessListCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"process", "list"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "list" {
		t.Fatalf("expected process list command, got %#v", cmd)
	}
}

func TestRootCommandIncludesProcessCleanupCommand(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"process", "cleanup"})
	if err != nil {
		t.Fatal(err)
	}
	if cmd == nil || cmd.Name() != "cleanup" {
		t.Fatalf("expected process cleanup command, got %#v", cmd)
	}
}

func TestProcessCleanupCommandDefinesFlags(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"process", "cleanup"})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"auto", "all", "yes"} {
		if cmd.Flags().Lookup(name) == nil {
			t.Fatalf("expected process cleanup command to define --%s", name)
		}
	}
}

func TestProcessListCommandArgCount(t *testing.T) {
	a := &app{}
	root := a.rootCommand()

	cmd, _, err := root.Find([]string{"process", "list"})
	if err != nil {
		t.Fatal(err)
	}
	expected := cobra.NoArgs
	if cmd.Args == nil {
		t.Fatal("expected process list to define Args validator")
	}
	dummy := &cobra.Command{Args: expected}
	if reflect.TypeOf(cmd.Args) != reflect.TypeOf(dummy.Args) {
		t.Fatalf("expected process list to use NoArgs validator")
	}
}

func TestProcessCleanupValidatesExclusiveModes(t *testing.T) {
	err := validateProcessCleanupArgs("", false, false, false)
	if err == nil || !strings.Contains(err.Error(), "requires a PID") {
		t.Fatalf("expected PID requirement error, got %v", err)
	}

	err = validateProcessCleanupArgs("123", true, false, false)
	if err == nil || !strings.Contains(err.Error(), "cannot be combined") {
		t.Fatalf("expected pid/auto conflict error, got %v", err)
	}

	err = validateProcessCleanupArgs("123", false, true, false)
	if err == nil || !strings.Contains(err.Error(), "cannot be combined") {
		t.Fatalf("expected pid/all conflict error, got %v", err)
	}

	err = validateProcessCleanupArgs("", true, true, false)
	if err == nil || !strings.Contains(err.Error(), "cannot be combined") {
		t.Fatalf("expected auto/all conflict error, got %v", err)
	}
}

func TestProcessCleanupYesRequiresAllFlag(t *testing.T) {
	err := validateProcessCleanupArgs("", false, false, true)
	if err == nil || !strings.Contains(err.Error(), "--yes requires --all") {
		t.Fatalf("expected --yes requires --all error, got %v", err)
	}

	err = validateProcessCleanupArgs("123", false, false, true)
	if err == nil || !strings.Contains(err.Error(), "--yes requires --all") {
		t.Fatalf("expected --yes requires --all error with pid, got %v", err)
	}
}

func TestProcessCleanupValidPID(t *testing.T) {
	err := validateProcessCleanupArgs("0", false, false, false)
	if err == nil || !strings.Contains(err.Error(), "positive integer") {
		t.Fatalf("expected positive integer error for PID 0, got %v", err)
	}

	err = validateProcessCleanupArgs("-1", false, false, false)
	if err == nil || !strings.Contains(err.Error(), "positive integer") {
		t.Fatalf("expected positive integer error for negative PID, got %v", err)
	}

	err = validateProcessCleanupArgs("abc", false, false, false)
	if err == nil || !strings.Contains(err.Error(), "positive integer") {
		t.Fatalf("expected positive integer error for non-numeric PID, got %v", err)
	}

	err = validateProcessCleanupArgs("1", false, false, false)
	if err != nil {
		t.Fatalf("expected valid PID 1 to pass, got %v", err)
	}

	err = validateProcessCleanupArgs(" 123 ", false, false, false)
	if err != nil {
		t.Fatalf("expected whitespace-padded PID to pass validation, got %v", err)
	}
}

func TestConfirmPromptWritesToProvidedWriter(t *testing.T) {
	var buf bytes.Buffer
	result := confirmPrompt(strings.NewReader(""), &buf, "Test prompt? [y/N] ")
	if result {
		t.Fatalf("confirmPrompt should return false with no input")
	}
	got := buf.String()
	if got != "Test prompt? [y/N] " {
		t.Fatalf("confirmPrompt output = %q, want %q", got, "Test prompt? [y/N] ")
	}
}

func TestConfirmPromptAcceptsYes(t *testing.T) {
	var buf bytes.Buffer
	result := confirmPrompt(strings.NewReader("yes"), &buf, "Prompt ")
	if !result {
		t.Fatalf("confirmPrompt should return true for 'yes'")
	}
}

func TestConfirmPromptAcceptsY(t *testing.T) {
	var buf bytes.Buffer
	result := confirmPrompt(strings.NewReader("y"), &buf, "Prompt ")
	if !result {
		t.Fatalf("confirmPrompt should return true for 'y'")
	}
}

func TestConfirmPromptRejectsNo(t *testing.T) {
	var buf bytes.Buffer
	result := confirmPrompt(strings.NewReader("n"), &buf, "Prompt ")
	if result {
		t.Fatalf("confirmPrompt should return false for 'n'")
	}
}

func stringSliceContains(items []string, want string) bool {
	for _, item := range items {
		if item == want {
			return true
		}
	}
	return false
}

// A nonempty current synthetic manifest prevents best-effort generation.
// It is a status fixture, not a project inventory or Office namespace proof.
func writeLSPCheckTypeDB(t testing.TB, dir string) {
	t.Helper()
	if err := os.WriteFile(filepath.Join(dir, "test.generated.json"), []byte(`{"types":[]}`), 0600); err != nil {
		t.Fatal(err)
	}
	if err := typedb.WriteManifest(dir, typedb.Manifest{Libraries: []typedb.ManifestLibrary{{Name: "Synthetic", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1, Output: "test.generated.json"}}}); err != nil {
		t.Fatal(err)
	}
	status, err := typedb.StatusFor(typedb.Options{Dir: dir})
	if err != nil || status.Stale {
		t.Fatalf("fixture must be current before CLI execution: %+v, %v", status, err)
	}
}
