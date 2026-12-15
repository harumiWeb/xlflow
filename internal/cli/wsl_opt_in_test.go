package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"reflect"
	"strings"
	"testing"
	"time"

	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/wsl"
)

func TestLinuxFileWorkflowsNeverProbeWindows(t *testing.T) {
	for _, platform := range []struct {
		os  string
		wsl bool
	}{{"linux", false}, {"linux", true}, {"darwin", false}} {
		t.Run(platform.os+stringBool(platform.wsl), func(t *testing.T) {
			t.Cleanup(stubWSLDelegationGlobals(t))
			hostOS = func() string { return platform.os }
			t.Setenv("XLFLOW_WSL", "0")
			t.Setenv("XLFLOW_WINDOWS_EXE", "/missing/xlflow.exe")
			isWSL = func() bool { return platform.wsl }
			checkWSLInterop = func() error { t.Fatal("local execution probed interop"); return nil }
			resolveWindowsExecutable = func(context.Context) (string, string, error) {
				t.Fatal("local execution searched Windows")
				return "", "", nil
			}
			translateWSLPath = func(context.Context, string) (string, error) {
				t.Fatal("local execution translated a path")
				return "", nil
			}
			newDelegatedCommand = func(context.Context, string, ...string) *exec.Cmd {
				t.Fatal("local execution launched Windows")
				return nil
			}
			dir := t.TempDir()
			for _, args := range [][]string{
				{"new", "Book.xlsm", "--no-update-check"},
				{"pull"}, {"push"}, {"push", "--backend", "file"},
				{"pack", "--template", "build/Book.xlsm", "--out", "build/Packed.xlsm"},
				{"doctor"}, {"doctor", "--workbook"}, {"capabilities"}, {"test", "list"},
			} {
				stdout, err := runBuildCommandForTest(dir, append([]string{"--json"}, args...)...)
				if err != nil {
					t.Fatalf("%v: %v\n%s", args, err, stdout)
				}
				var env output.Envelope
				if err := json.Unmarshal([]byte(stdout), &env); err != nil {
					t.Fatal(err)
				}
				if args[0] == "doctor" || args[0] == "capabilities" {
					execution := mapValue(mapValue(env.Diagnostics)["execution"])
					if execution["target"] != "local" || execution["backend"] != "file" || execution["interop_probed"] != false || execution["interop_available"] != nil {
						t.Fatalf("diagnostics: %#v", execution)
					}
				}
			}
			importDir := t.TempDir()
			workbook, err := os.ReadFile(filepath.Join(dir, "build", "Book.xlsm"))
			if err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(filepath.Join(importDir, "Source.xlsm"), workbook, 0o600); err != nil {
				t.Fatal(err)
			}
			if stdout, err := runBuildCommandForTest(importDir, "--json", "init", "Source.xlsm", "--no-update-check"); err != nil {
				t.Fatalf("init: %v\n%s", err, stdout)
			}
			if err := os.MkdirAll(filepath.Join(dir, ".xlflow"), 0o755); err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(filepath.Join(dir, ".xlflow", "session.json"), []byte(`{"pid":42,"workbook_path":"C:\\shared\\build\\Book.xlsm"}`), 0o600); err != nil {
				t.Fatal(err)
			}
			before, err := os.ReadFile(filepath.Join(dir, "build", "Book.xlsm"))
			if err != nil {
				t.Fatal(err)
			}
			stdout, err := runBuildCommandForTest(dir, "--json", "push")
			if output.ExitCode(err) != output.ExitConfig || jsonErrorCode(t, stdout) != "push_active_session" {
				t.Fatalf("foreign session safety: %v\n%s", err, stdout)
			}
			after, err := os.ReadFile(filepath.Join(dir, "build", "Book.xlsm"))
			if err != nil {
				t.Fatal(err)
			}
			if !bytes.Equal(before, after) {
				t.Fatal("blocked push modified workbook")
			}
		})
	}
}

func stringBool(value bool) string {
	if value {
		return "WSL including no-interop kernels"
	}
	return "ordinary Linux"
}

func TestWSLOptInPrecedenceAndFlagPlacement(t *testing.T) {
	for _, tc := range []struct {
		name, env string
		args      []string
		delegated bool
		code      string
	}{
		{name: "unset", args: []string{"run", "Main.Run"}, code: "environment"},
		{name: "backend alone", args: []string{"push", "--backend", "excel"}, code: "environment"},
		{name: "env", env: "1", args: []string{"run", "Main.Run"}, delegated: true},
		{name: "root flag", args: []string{"--wsl", "run", "Main.Run"}, delegated: true},
		{name: "trailing flag", args: []string{"run", "Main.Run", "--wsl"}, delegated: true},
		{name: "file on Windows", args: []string{"push", "--wsl", "--backend", "file"}, delegated: true},
		{name: "Windows default", args: []string{"push", "--wsl"}, delegated: true},
		{name: "plain new", args: []string{"new", "Standalone.xlsm", "--plain", "--wsl"}, delegated: true},
		{name: "CLI overrides invalid env", env: "invalid", args: []string{"run", "Main.Run", "--wsl"}, delegated: true},
		{name: "disable env", env: "1", args: []string{"run", "Main.Run", "--wsl=false"}, code: "environment"},
		{name: "invalid env", env: "true", args: []string{"run", "Main.Run"}, code: "wsl_args_invalid"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			t.Cleanup(stubWSLDelegationGlobals(t))
			t.Setenv("XLFLOW_WSL", tc.env)
			isWSL = func() bool { return true }
			t.Setenv("GO_WANT_WSL_HELPER_PROCESS", "1")
			t.Setenv("WSL_HELPER_MODE", "echo")
			translateWSLPath = func(context.Context, string) (string, error) { return `C:\project`, nil }
			resolveWindowsExecutable = func(context.Context) (string, string, error) { return "ignored.exe", `C:\xlflow.exe`, nil }
			translateWSLArgs = func(_ context.Context, args []string) ([]string, error) { return args, nil }
			newDelegatedCommand = delegatedHelperCommand
			args := append([]string{"--json"}, tc.args...)
			var stdout bytes.Buffer
			a := &app{cwd: t.TempDir(), rawArgs: args, stdout: &stdout, stderr: &bytes.Buffer{}}
			writePackConfig(t, a.cwd)
			writePackTemplate(t, a.cwd, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
			writePackSourceModule(t, a.cwd, "src/modules/Main.bas", []byte("Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\nEnd Sub\n"))
			root := a.rootCommand()
			root.SetArgs(args)
			err := root.Execute()
			if tc.delegated {
				if !errors.Is(err, errWSLDelegated) {
					t.Fatalf("delegation: %v\n%s", err, &stdout)
				}
				if strings.Contains(stdout.String(), "--wsl") || !strings.Contains(stdout.String(), "WSL_REQUEST=0") {
					t.Fatalf("recursion request leaked: %s", &stdout)
				}
				if tc.name == "Windows default" && strings.Contains(stdout.String(), "--backend") {
					t.Fatalf("Linux default leaked: %s", &stdout)
				}
				if tc.name == "plain new" && !strings.Contains(stdout.String(), "new|Standalone.xlsm|--plain") {
					t.Fatalf("plain creation option lost: %s", &stdout)
				}
				if tc.name == "file on Windows" && !strings.Contains(stdout.String(), "--backend|file") {
					t.Fatalf("explicit backend lost: %s", &stdout)
				}
			} else if err == nil || jsonErrorCode(t, stdout.String()) != tc.code {
				t.Fatalf("expected %s: %v\n%s", tc.code, err, &stdout)
			}
		})
	}
}

func TestExplicitDelegationFailuresNeverFallback(t *testing.T) {
	for _, stage := range []string{"environment", "native Windows", "interop", "cwd", "binary", "arguments", "launch"} {
		t.Run(stage, func(t *testing.T) {
			t.Cleanup(stubWSLDelegationGlobals(t))
			isWSL = func() bool { return true }
			translateWSLPath = func(context.Context, string) (string, error) { return `C:\project`, nil }
			resolveWindowsExecutable = func(context.Context) (string, string, error) { return "missing.exe", `C:\missing.exe`, nil }
			translateWSLArgs = func(_ context.Context, args []string) ([]string, error) { return args, nil }
			want := "windows_xlflow_execution_failed"
			switch stage {
			case "environment":
				isWSL = func() bool { return false }
				want = "wsl_environment_unsupported"
			case "native Windows":
				hostOS = func() string { return "windows" }
				want = "wsl_environment_unsupported"
			case "interop":
				checkWSLInterop = func() error { return &wsl.Error{Code: "wsl_interop_unavailable", Message: "enable interop"} }
				want = "wsl_interop_unavailable"
			case "cwd":
				translateWSLPath = func(context.Context, string) (string, error) {
					return "", &wsl.Error{Code: "wsl_project_path_unsupported", Message: "use /mnt/c"}
				}
				want = "wsl_project_path_unsupported"
			case "binary":
				resolveWindowsExecutable = func(context.Context) (string, string, error) {
					return "", "", &wsl.Error{Code: "windows_xlflow_not_found", Message: "install Windows xlflow"}
				}
				want = "windows_xlflow_not_found"
			case "arguments":
				translateWSLArgs = func(context.Context, []string) ([]string, error) {
					return nil, &wsl.Error{Code: "wsl_path_translation_failed", Message: "check wslpath"}
				}
				want = "wsl_path_translation_failed"
			}
			args := []string{"--json", "new", "Book.xlsm", "--wsl"}
			var stdout bytes.Buffer
			a := &app{cwd: t.TempDir(), rawArgs: args, stdout: &stdout, stderr: &bytes.Buffer{}}
			root := a.rootCommand()
			root.SetArgs(args)
			err := root.Execute()
			if output.ExitCode(err) != output.ExitEnvironment || jsonErrorCode(t, stdout.String()) != want {
				t.Fatalf("failure: %v\n%s", err, &stdout)
			}
			if _, err := os.Stat(filepath.Join(a.cwd, "xlflow.toml")); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("local fallback occurred: %v", err)
			}
		})
	}
}

func TestConsumeWSLFlagsPreservesValuesAndDelimiter(t *testing.T) {
	root := (&app{}).rootCommand()
	cmd, _, err := root.Find([]string{"run"})
	if err != nil {
		t.Fatal(err)
	}
	cmd.Flags().AddFlagSet(root.PersistentFlags())
	args := []string{"--wsl", "run", "Main.Run", "--arg", "--wsl", "--wsl=true", "--", "--wsl"}
	want := []string{"run", "Main.Run", "--arg", "--wsl", "--", "--wsl"}
	if got := consumeWSLFlags(cmd, args); !reflect.DeepEqual(got, want) {
		t.Fatalf("args=%q, want %q", got, want)
	}
}

func TestDelegationCancellationReapsChild(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("GO_WANT_WSL_HELPER_PROCESS", "1")
	t.Setenv("WSL_HELPER_MODE", "wait")
	newDelegatedCommand = delegatedHelperCommand
	ctx, cancel := context.WithTimeout(t.Context(), 100*time.Millisecond)
	defer cancel()
	a := &app{cwd: t.TempDir(), stdout: &bytes.Buffer{}, stderr: &bytes.Buffer{}}
	start := time.Now()
	err := a.runDelegatedCommandWithEnvironment(ctx, "run", "ignored.exe", []string{"run"}, delegatedEnvironment())
	if err == nil || time.Since(start) > 5*time.Second {
		t.Fatalf("child not cancelled/reaped: %v", err)
	}
}

func TestNativeWindowsDefaultsRemainExcel(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	hostOS = func() string { return "windows" }
	isWSL = func() bool { return false }
	checkWSLInterop = func() error { t.Fatal("native Windows probed WSL interop"); return nil }
	root := (&app{}).rootCommand()
	push, _, err := root.Find([]string{"push"})
	if err != nil {
		t.Fatal(err)
	}
	if flag := push.Flags().Lookup("backend"); flag.DefValue != "excel" {
		t.Fatalf("Windows default = %s", flag.DefValue)
	}
	create, _, err := root.Find([]string{"new"})
	if err != nil {
		t.Fatal(err)
	}
	if create.Flags().Lookup("code-page") != nil {
		t.Fatal("Windows new received Linux-only flags")
	}
	stdout, err := runBuildCommandForTest(t.TempDir(), "--json", "capabilities")
	if err != nil {
		t.Fatal(err)
	}
	var env output.Envelope
	if err := json.Unmarshal([]byte(stdout), &env); err != nil {
		t.Fatal(err)
	}
	execution := mapValue(mapValue(env.Diagnostics)["execution"])
	if execution["backend"] != "excel" || execution["target"] != "local" || execution["interop_probed"] != false {
		t.Fatalf("Windows execution: %#v", execution)
	}
}

func TestDoctorDelegationProbeStates(t *testing.T) {
	for _, tc := range []struct {
		name        string
		unsupported bool
	}{{name: "unavailable"}, {name: "unprobed unsupported host", unsupported: true}} {
		t.Run(tc.name, func(t *testing.T) {
			t.Cleanup(stubWSLDelegationGlobals(t))
			isWSL = func() bool { return !tc.unsupported }
			checkWSLInterop = func() error { return &wsl.Error{Code: "wsl_interop_unavailable", Message: "enable interop"} }
			args := []string{"--json", "doctor", "--wsl"}
			var stdout bytes.Buffer
			a := &app{cwd: t.TempDir(), rawArgs: args, stdout: &stdout}
			root := a.rootCommand()
			root.SetArgs(args)
			err := root.Execute()
			if output.ExitCode(err) != output.ExitEnvironment {
				t.Fatalf("error=%v", err)
			}
			var env output.Envelope
			if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
				t.Fatal(err)
			}
			execution := mapValue(mapValue(env.Diagnostics)["execution"])
			if tc.unsupported {
				if execution["interop_probed"] != false || execution["interop_available"] != nil {
					t.Fatalf("unprobed: %#v", execution)
				}
			} else {
				if execution["interop_probed"] != true || execution["interop_available"] != false {
					t.Fatalf("unavailable: %#v", execution)
				}
			}
		})
	}
}
