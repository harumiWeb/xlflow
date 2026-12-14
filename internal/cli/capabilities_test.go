package cli

import (
	"bytes"
	"encoding/json"
	"runtime"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

func TestCapabilitiesCommandWritesV1JSONEnvelope(t *testing.T) {
	var stdout bytes.Buffer
	a := &app{stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "capabilities"})

	if err := root.Execute(); err != nil {
		t.Fatalf("capabilities command error = %v, exit = %d", err, output.ExitCode(err))
	}

	var got struct {
		Status       string                    `json:"status"`
		Command      string                    `json:"command"`
		Capabilities coordination.Capabilities `json:"capabilities"`
	}
	if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
		t.Fatalf("decode capabilities JSON: %v\n%s", err, stdout.String())
	}
	if got.Status != output.StatusOK || got.Command != "capabilities" {
		t.Fatalf("envelope = %#v", got)
	}
	if got.Capabilities.CapabilityVersion != coordination.CapabilityVersion {
		t.Fatalf("capability version = %d, want %d", got.Capabilities.CapabilityVersion, coordination.CapabilityVersion)
	}
	push, ok := got.Capabilities.Commands["push"]
	if !ok {
		t.Fatal("push capability missing")
	}
	if len(push.CLIPaths) != 1 || push.CLIPaths[0] != "push" || push.ResourceScope != coordination.ResourceWorkbook || push.OperationKind != coordination.OperationMutate || push.ParallelSafe || !push.RetryableWhenBusy || push.DefaultWaitPolicy != coordination.WaitFail || push.RecoveryBehavior != coordination.RecoveryBlock || !push.RequiresExcel {
		t.Fatalf("push capability = %#v", push)
	}
	check, ok := got.Capabilities.Commands["encoding.check"]
	if !ok || len(check.CLIPaths) != 1 || check.CLIPaths[0] != "encoding check" || check.ResourceScope != coordination.ResourceNone || check.OperationKind != coordination.OperationRead || !check.ParallelSafe || check.RequiresExcel {
		t.Fatalf("encoding.check capability = %#v", check)
	}
	convert, ok := got.Capabilities.Commands["encoding.convert"]
	if !ok || len(convert.CLIPaths) != 1 || convert.CLIPaths[0] != "encoding convert" || convert.ResourceScope != coordination.ResourceWorkbook || convert.OperationKind != coordination.OperationMutate || convert.ParallelSafe || !convert.RetryableWhenBusy || convert.DefaultWaitPolicy != coordination.WaitFail || convert.RecoveryBehavior != coordination.RecoveryNotApplicable || convert.RequiresExcel {
		t.Fatalf("encoding.convert capability = %#v", convert)
	}
	pack, ok := got.Capabilities.Commands["pack"]
	if !ok || len(pack.CLIPaths) != 1 || pack.CLIPaths[0] != "pack" || pack.ResourceScope != coordination.ResourceWorkbook || pack.OperationKind != coordination.OperationMutate || pack.ParallelSafe || !pack.RetryableWhenBusy || pack.DefaultWaitPolicy != coordination.WaitFail || pack.RecoveryBehavior != coordination.RecoveryBlock || pack.RequiresExcel {
		t.Fatalf("pack capability = %#v", pack)
	}
}

func TestPushHelpAndCapabilitiesUseHostDefault(t *testing.T) {
	originalWSL := isWSL
	t.Cleanup(func() { isWSL = originalWSL })
	t.Setenv("XLFLOW_WSL", "0")
	for _, tc := range []struct {
		name string
		wsl  bool
	}{
		{name: "local host"},
		{name: "WSL", wsl: true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			isWSL = func() bool { return tc.wsl }
			want := "excel"
			nativeLinux := usesFileBackend(hostOS())
			if nativeLinux {
				want = "file"
			}
			help, err := executeDocsTestCommand(t, "push", "--help")
			if err != nil || !strings.Contains(help, `(default "`+want+`")`) {
				t.Fatalf("push help missing default %q: %v\n%s", want, err, help)
			}
			rootHelp, err := executeDocsTestCommand(t, "--help")
			if err != nil {
				t.Fatal(err)
			}
			start := strings.Index(rootHelp, "File-based workbook and VBA source workflows:")
			windows := strings.Index(rootHelp, "Windows Excel commands:")
			if nativeLinux && (start < 0 || windows <= start ||
				!strings.Contains(rootHelp[start:windows], "  pack ") ||
				!strings.Contains(rootHelp[start:windows], "  init ") ||
				!strings.Contains(rootHelp[start:windows], "  new ") ||
				strings.Contains(rootHelp[windows:], "  new ") ||
				strings.Contains(rootHelp[windows:], "  init ") ||
				!strings.Contains(rootHelp, "xlflow init <workbook.xlsm>") ||
				!strings.Contains(rootHelp, "xlflow docs show start-project")) {
				t.Fatalf("unexpected Linux command discovery:\n%s", rootHelp)
			}
			if !nativeLinux && (start >= 0 || windows >= 0) {
				t.Fatalf("Linux command grouping on %s (WSL %t):\n%s", runtime.GOOS, tc.wsl, rootHelp)
			}
			stdout, err := executeDocsTestCommand(t, "capabilities", "--json")
			if err != nil {
				t.Fatal(err)
			}
			var env struct {
				Capabilities coordination.Capabilities `json:"capabilities"`
			}
			if err := json.Unmarshal([]byte(stdout), &env); err != nil {
				t.Fatal(err)
			}
			push := env.Capabilities.Commands["push"]
			if push.DefaultBackend != want || push.Backends["file"].RequiresExcel || !push.Backends["excel"].RequiresExcel {
				t.Fatalf("push capability = %#v, want default %q", push, want)
			}
			create := env.Capabilities.Commands["new"]
			if nativeLinux {
				if create.RequiresExcel || create.DefaultBackend != "file" || create.ResourceScope != coordination.ResourceSourceTree ||
					!create.RetryableWhenBusy || create.RecoveryBehavior != coordination.RecoveryNotApplicable {
					t.Fatalf("native Linux new capability = %#v", create)
				}
			} else if !create.RequiresExcel || create.ResourceScope != coordination.ResourceWorkbook {
				t.Fatalf("Excel new capability = %#v", create)
			}
			newHelp, err := executeDocsTestCommand(t, "new", "--help")
			if err != nil || strings.Contains(newHelp, "--code-page") != nativeLinux {
				t.Fatalf("unexpected new help: %v\n%s", err, newHelp)
			}
			if len(env.Capabilities.Commands) != len(coordination.PublicCapabilities().Commands) {
				t.Fatal("capabilities command inventory differs from registry")
			}
		})
	}
}

func TestCapabilitiesCommandDoesNotRequireAWorkbook(t *testing.T) {
	var stdout bytes.Buffer
	a := &app{cwd: t.TempDir(), stdout: &stdout, stderr: &bytes.Buffer{}}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "capabilities"})

	if err := root.Execute(); err != nil {
		t.Fatalf("capabilities command without project error = %v", err)
	}
}
