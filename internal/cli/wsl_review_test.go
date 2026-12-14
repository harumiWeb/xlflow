package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

func TestLocalDoctorWorkbookReadabilityFailureKeepsExecution(t *testing.T) {
	for _, kind := range []string{"missing", "directory", "regular"} {
		t.Run(kind, func(t *testing.T) {
			t.Cleanup(stubWSLDelegationGlobals(t))
			t.Setenv("XLFLOW_WSL", "0")
			root := t.TempDir()
			writePackConfig(t, root)
			workbook := filepath.Join(root, "build", "Book.xlsm")
			if kind != "missing" {
				if err := os.MkdirAll(filepath.Dir(workbook), 0o755); err != nil {
					t.Fatal(err)
				}
				if kind == "directory" {
					if err := os.Mkdir(workbook, 0o755); err != nil {
						t.Fatal(err)
					}
				} else if err := os.WriteFile(workbook, []byte("readable"), 0o600); err != nil {
					t.Fatal(err)
				}
			}
			stdout, err := runBuildCommandForTest(root, "doctor", "--workbook", "--json")
			var env output.Envelope
			if decodeErr := json.Unmarshal([]byte(stdout), &env); decodeErr != nil {
				t.Fatal(decodeErr)
			}
			execution := mapValue(mapValue(env.Diagnostics)["execution"])
			if execution["target"] != "local" || execution["interop_probed"] != false || execution["interop_available"] != nil {
				t.Fatalf("execution: %#v", execution)
			}
			if kind == "regular" {
				if err != nil || mapValue(env.Diagnostics)["saved_workbook_readable"] != true {
					t.Fatalf("regular: %v\n%s", err, stdout)
				}
			} else if output.ExitCode(err) != output.ExitEnvironment || env.Error == nil || env.Error.Code != "doctor_saved_workbook_unreadable" {
				t.Fatalf("%s: %v\n%s", kind, err, stdout)
			}
		})
	}
}

func TestLocalDoctorTextShowsProjectWarningsAndTypeDB(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	stdout, err := runBuildCommandForTest(t.TempDir(), "doctor", "--workbook")
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{"project_config_missing", "doctor_workbook_skipped", "Generated Type DB"} {
		if !strings.Contains(stdout, want) {
			t.Fatalf("missing %s:\n%s", want, stdout)
		}
	}
	if strings.Contains(stdout, "Excel automation") {
		t.Fatalf("local doctor claimed Excel check:\n%s", stdout)
	}
}

func TestLocalPackOutputLeaseBlocksBeforePublication(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	rootDir := t.TempDir()
	writePackConfig(t, rootDir)
	manager, err := coordination.NewManager(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	outputPath := filepath.Join(rootDir, "artifact.xlsm")
	if err := os.WriteFile(outputPath, []byte("previous artifact"), 0o600); err != nil {
		t.Fatal(err)
	}
	identity, err := coordination.NewWorkbookIdentity(rootDir, outputPath)
	if err != nil {
		t.Fatal(err)
	}
	lease, err := manager.Acquire(context.Background(), coordination.AcquireRequest{Identity: identity, Command: "pack", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = lease.Release() }()
	var stdout bytes.Buffer
	a := &app{cwd: rootDir, stdout: &stdout, stderr: &bytes.Buffer{}, coordination: manager}
	root := a.rootCommand()
	root.SetArgs([]string{"pack", "--blank", "--out", outputPath, "--json"})
	err = root.Execute()
	if output.ExitCode(err) != output.ExitEnvironment || jsonErrorCode(t, stdout.String()) != coordination.WorkbookBusyCode {
		t.Fatalf("pack bypassed lease: %v\n%s", err, &stdout)
	}
	body, err := os.ReadFile(outputPath)
	if err != nil || string(body) != "previous artifact" {
		t.Fatalf("artifact changed: %q, %v", body, err)
	}
	if err := lease.Release(); err != nil {
		t.Fatal(err)
	}
	leases, release, err := a.acquireWorkbookCoordination(context.Background(), "pack", []string{outputPath}, false)
	if err != nil {
		t.Fatal(err)
	}
	defer release()
	if leases.Lease(identity) == nil {
		t.Fatal("pack did not retain output lease")
	}
}
