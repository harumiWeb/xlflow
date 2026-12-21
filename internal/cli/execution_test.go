package cli

import (
	"context"
	"encoding/json"
	"os"
	"os/exec"
	"testing"

	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

func TestPortableDoctorCapabilitiesBackendContract(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	for _, platform := range []string{"darwin", "linux"} {
		t.Run(platform, func(t *testing.T) {
			hostOS = func() string { return platform }
			t.Setenv("XLFLOW_WSL", "0")
			stdout, err := runBuildCommandForTest(t.TempDir(), "capabilities", "--json")
			if err != nil {
				t.Fatal(err)
			}
			var envelope struct {
				Capabilities struct {
					Commands map[string]coordination.CommandCapability `json:"commands"`
				} `json:"capabilities"`
			}
			if err := json.Unmarshal([]byte(stdout), &envelope); err != nil {
				t.Fatal(err)
			}
			doctor := envelope.Capabilities.Commands["doctor"]
			file, ok := doctor.Backends["file"]
			if doctor.DefaultBackend != "file" || doctor.RequiresExcel || len(doctor.Backends) != 1 || !ok || file.RequiresExcel {
				t.Fatalf("doctor backend contract: %#v", doctor)
			}
		})
	}
}

// These preflight contract tests model a supported Windows Excel command.
// Native Mac tests separately assert refusal before source preparation.
func useWindowsExcelHostForTest(t *testing.T) {
	t.Helper()
	original := hostOS
	hostOS = func() string { return "windows" }
	t.Cleanup(func() { hostOS = original })
}

func TestDarwinRejectsExcelAndDelegationBeforeEffects(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	hostOS = func() string { return "darwin" }
	isWSL = func() bool { t.Fatal("macOS must not detect WSL"); return false }
	checkWSLInterop = func() error { t.Fatal("macOS probed interop"); return nil }
	resolveWindowsExecutable = func(context.Context) (string, string, error) {
		t.Fatal("macOS searched Windows executables")
		return "", "", nil
	}
	newDelegatedCommand = func(context.Context, string, ...string) *exec.Cmd {
		t.Fatal("macOS launched Windows")
		return nil
	}
	for _, args := range [][]string{
		{"form", "migrate", "sidecar"},
		{"pull", "--backend", "excel"}, {"push", "--backend", "excel"},
		{"run", "Main.Run"}, {"test"}, {"check"}, {"session", "start"}, {"save", "--session"},
		{"inspect", "workbook", "--session"}, {"form", "build", "missing.json"},
		{"module", "install", "--push"}, {"build"}, {"macros"}, {"process", "list"},
		{"new", "--wsl"}, {"doctor", "--wsl"}, {"new"},
	} {
		t.Run(args[0], func(t *testing.T) {
			t.Setenv("XLFLOW_WSL", "0")
			if len(args) == 1 && args[0] == "new" {
				t.Setenv("XLFLOW_WSL", "1")
			}
			dir := t.TempDir()
			stdout, err := runBuildCommandForTest(dir, append([]string{"--json"}, args...)...)
			if output.ExitCode(err) != output.ExitEnvironment {
				t.Fatalf("%v: expected environment failure: %v\n%s", args, err, stdout)
			}
			code := jsonErrorCode(t, stdout)
			if code != "environment" && code != "wsl_environment_unsupported" {
				t.Fatalf("unexpected code %s", code)
			}
			entries, err := os.ReadDir(dir)
			if err != nil || len(entries) != 0 {
				t.Fatalf("failure changed project: %v %v", entries, err)
			}
		})
	}
}
