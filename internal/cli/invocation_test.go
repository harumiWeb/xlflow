package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/output"
)

func TestVersionFlagPointsToVersionCommand(t *testing.T) {
	for _, args := range [][]string{{"--version"}, {"--version", "--json"}, {"--json", "--version"}} {
		var stdout, stderr bytes.Buffer
		a := &app{stdout: &stdout, stderr: &stderr, rawArgs: args}
		root := a.rootCommand()
		root.SetArgs(args)
		err := a.executeRoot(root)
		if code := output.ExitCode(err); code != output.ExitConfig {
			t.Fatalf("%v: exit = %d, want %d (err=%v)", args, code, output.ExitConfig, err)
		}
		if len(args) == 1 {
			if stdout.Len() != 0 || !strings.Contains(stderr.String(), `Run "xlflow version" for build information.`) {
				t.Fatalf("%v: stdout=%q stderr=%q", args, &stdout, &stderr)
			}
			continue
		}
		var env output.Envelope
		if stderr.Len() != 0 || json.Unmarshal(stdout.Bytes(), &env) != nil {
			t.Fatalf("%v: stdout=%q stderr=%q, want one JSON envelope", args, &stdout, &stderr)
		}
		if env.Status != output.StatusFailed || env.Command != "xlflow" || env.Error == nil ||
			env.Error.Code != "cli_args_invalid" || !reflect.DeepEqual(env.Error.Suggestions, []string{"xlflow version"}) {
			t.Fatalf("%v: unexpected envelope: %s", args, &stdout)
		}
	}
}

func TestCLIInvocationFeedback(t *testing.T) {
	for _, tc := range []struct {
		name    string
		args    []string
		command string
		message string
		code    string
		json    bool
	}{
		{"missing workbook", []string{"init"}, "init", "accepts 1 arg(s), received 0", "cli_args_invalid", false},
		{"extra workbook", []string{"init", "one.xlsm", "two.xlsm", "--json"}, "init", "accepts 1 arg(s), received 2", "cli_args_invalid", true},
		{"unknown flag", []string{"init", "--bogus"}, "init", "unknown flag: --bogus", "cli_args_invalid", false},
		{"json before invalid flag", []string{"--json", "init", "--bogus"}, "init", "unknown flag: --bogus", "cli_args_invalid", true},
		{"json after invalid flag", []string{"init", "--bogus", "--json"}, "init", "unknown flag: --bogus", "cli_args_invalid", true},
		{"json disabled after invalid flag", []string{"--json", "init", "--bogus", "--json=false"}, "init", "unknown flag: --bogus", "cli_args_invalid", false},
		{"json after delimiter", []string{"init", "--bogus", "--", "--json"}, "init", "unknown flag: --bogus", "cli_args_invalid", false},
		{"json used as flag value", []string{"init", "--bogus=bad", "--bridge", "--json"}, "init", "unknown flag: --bogus", "cli_args_invalid", false},
		{"root parse error", []string{"--wait-timeout=invalid", "--json"}, "xlflow", "invalid duration", "cli_args_invalid", true},
		{"nested parse error", []string{"docs", "show", "--bogus", "--json"}, "docs show", "unknown flag: --bogus", "cli_args_invalid", true},
		{"existing argument error", []string{"fix", "--json"}, "fix", "at least one source file is required", "fix_args_invalid", true},
		{"existing command error", []string{"push", "--backend=invalid", "--json"}, "push", "invalid", "push_args_invalid", true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			var stdout, stderr bytes.Buffer
			a := &app{cwd: t.TempDir(), stdout: &stdout, stderr: &stderr, rawArgs: tc.args}
			root := a.rootCommand()
			root.SetArgs(tc.args)
			err := a.executeRoot(root)
			if code := output.ExitCode(err); code != output.ExitConfig {
				t.Fatalf("exit = %d, want %d (err=%v)", code, output.ExitConfig, err)
			}
			commandPath := tc.command
			if commandPath != "xlflow" {
				commandPath = "xlflow " + commandPath
			}
			help := commandPath + " --help"
			if !tc.json {
				if stdout.Len() != 0 || !strings.Contains(stderr.String(), tc.message) || !strings.Contains(stderr.String(), help) {
					t.Fatalf("stdout=%q stderr=%q, want message and help on stderr", &stdout, &stderr)
				}
				return
			}
			var env output.Envelope
			if stderr.Len() != 0 || json.Unmarshal(stdout.Bytes(), &env) != nil {
				t.Fatalf("stdout=%q stderr=%q, want one JSON envelope", &stdout, &stderr)
			}
			if env.Status != output.StatusFailed || env.Command != tc.command || env.Error == nil ||
				env.Error.Code != tc.code || !strings.Contains(env.Error.Message, tc.message) {
				t.Fatalf("unexpected error envelope: %s", &stdout)
			}
			if tc.code == "cli_args_invalid" && !reflect.DeepEqual(env.Error.Suggestions, []string{help}) {
				t.Fatalf("suggestions = %v, want %q", env.Error.Suggestions, help)
			}
		})
	}
}

func TestFilePushPreflightReportsSavedWorkbook(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	writePackSourceModule(t, dir, filepath.Join("src", "modules", "Main.bas"), []byte("Option Explicit\n"))
	cfg, err := config.Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	workbook := filepath.Join(dir, cfg.Excel.Path)
	before, err := os.ReadFile(workbook)
	if err != nil {
		t.Fatal(err)
	}
	for _, jsonFlag := range [][]string{nil, {"--json"}} {
		args := append([]string{"push", "--backend=file"}, jsonFlag...)
		stdout, err := runBuildCommandForTest(dir, args...)
		if code := output.ExitCode(err); code != output.ExitValidation {
			t.Fatalf("%v: exit=%d err=%v output=%s", args, code, err, stdout)
		}
		if !strings.Contains(stdout, "pushing to the saved workbook") ||
			!strings.Contains(stdout, "VB031") || !strings.Contains(stdout, "blocked by source preflight") ||
			strings.Contains(stdout, "Excel automation") || strings.Contains(stdout, "VBA editor dialog") {
			t.Fatalf("%v: unexpected preflight feedback: %s", args, stdout)
		}
		if len(jsonFlag) > 0 && jsonErrorCode(t, stdout) != "lint_failed" {
			t.Fatalf("%v: unexpected error code: %s", args, stdout)
		}
	}
	after, err := os.ReadFile(workbook)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(after, before) {
		t.Fatal("preflight failure modified the workbook")
	}
}
