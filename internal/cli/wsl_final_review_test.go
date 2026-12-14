package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

func TestCommonCleanupWarningKeepsSuccessfulCLIResult(t *testing.T) {
	if runtime.GOOS != "windows" {
		t.Skip("Windows final-volume common namespace")
	}
	manager, err := coordination.NewDefaultManager()
	if err != nil {
		t.Fatal(err)
	}
	root := t.TempDir()
	identity, err := coordination.NewWorkbookIdentity(root, "Book.xlsm")
	if err != nil {
		t.Fatal(err)
	}
	lease, err := manager.Acquire(t.Context(), coordination.AcquireRequest{Identity: identity, Command: "pack", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	marker := lease.CommonMarker()
	if marker == "" {
		t.Fatal("common admission missing")
	}
	t.Cleanup(func() { _ = os.Remove(marker) })
	if err := os.WriteFile(marker, []byte(`{"token":"foreign","key":"foreign"}`), 0600); err != nil {
		t.Fatal(err)
	}
	var stdout bytes.Buffer
	a := &app{cwd: root, stdout: &stdout, json: true, coordination: manager, activeLeases: coordination.NewLeaseSet(lease)}
	env := output.New("pack")
	env.Build = map[string]any{"published": true}
	if err := a.write(env, output.ExitSuccess); err != nil {
		t.Fatal(err)
	}
	var result map[string]any
	if err := json.Unmarshal(stdout.Bytes(), &result); err != nil {
		t.Fatal(err)
	}
	if result["status"] != "ok" || mapValue(result["build"])["published"] != true || !strings.Contains(stdout.String(), "coordination_cleanup_failed") || !strings.Contains(stdout.String(), "marker") {
		t.Fatalf("cleanup hid publication: %s", &stdout)
	}
	if _, err := os.Stat(marker); err != nil {
		t.Fatal("foreign marker removed", err)
	}
}

func TestLocalRollbackAdmissionBlocksBeforeBackupOrRestore(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	writePackConfig(t, root)
	workbook := filepath.Join(root, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(workbook), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(workbook, []byte("unchanged"), 0600); err != nil {
		t.Fatal(err)
	}
	manager, err := coordination.NewManager(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	identity, err := coordination.NewWorkbookIdentity(root, workbook)
	if err != nil {
		t.Fatal(err)
	}
	held, err := manager.Acquire(context.Background(), coordination.AcquireRequest{Identity: identity, Command: "push", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = held.Release() }()
	var stdout bytes.Buffer
	a := &app{cwd: root, stdout: &stdout, stderr: &bytes.Buffer{}, coordination: manager}
	command := a.rootCommand()
	command.SetArgs([]string{"rollback", "--latest", "--json"})
	err = command.Execute()
	if output.ExitCode(err) != output.ExitEnvironment || jsonErrorCode(t, stdout.String()) != coordination.WorkbookBusyCode {
		t.Fatalf("rollback entered body: %v %s", err, &stdout)
	}
	body, err := os.ReadFile(workbook)
	if err != nil || string(body) != "unchanged" {
		t.Fatalf("workbook changed: %s %v", body, err)
	}
}

func TestLocalRecoveryWithoutMarkerIsIdempotent(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	writePackConfig(t, root)
	stdout, err := runBuildCommandForTest(root, "recovery", "clear", "--wsl=false", "--json")
	if err != nil {
		t.Fatalf("%v %s", err, stdout)
	}
	var env output.Envelope
	if err := json.Unmarshal([]byte(stdout), &env); err != nil {
		t.Fatal(err)
	}
	recovery := mapValue(env.Recovery)
	if recovery["required"] != false || recovery["cleared"] != false {
		t.Fatalf("unexpected recovery: %#v", recovery)
	}
}

func TestLocalStatusDoesNotClaimUnprobedWindowsState(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	writePackConfig(t, root)
	stdout, err := runBuildCommandForTest(root, "status", "--json")
	if err != nil {
		t.Fatalf("%v %s", err, stdout)
	}
	var raw map[string]any
	if err := json.Unmarshal([]byte(stdout), &raw); err != nil {
		t.Fatal(err)
	}
	session := mapValue(raw["session"])
	if session["unprobed"] != true || session["active"] != nil || session["dirty"] != nil || mapValue(raw["state"])["workbook_saved"] != nil {
		t.Fatalf("unprobed state claimed known: %s", stdout)
	}
}

func TestLocalFilePullWarnsFromWindowsSessionMetadataWithoutIdentityProbe(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	if err := os.MkdirAll(filepath.Join(root, ".xlflow"), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(root, ".xlflow", "session.json"), []byte(`{"workbook_path":"C:\\work\\Book.xlsm","pid":12345}`), 0600); err != nil {
		t.Fatal(err)
	}
	a := &app{cwd: root}
	env := output.New("pull")
	a.attachFilePullSessionWarning(&env, filepath.Join(root, "Book.xlsm"))
	body, _ := json.Marshal(env.Warnings)
	if !strings.Contains(string(body), "file_pull_live_session_ignored") {
		t.Fatalf("Windows session silently ignored: %s", body)
	}
}

func TestLocalBlankPackIgnoresUnrelatedConfiguredWorkbookLease(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	writePackConfig(t, root)
	writePackSourceTree(t, root, false)
	manager, err := coordination.NewManager(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	identity, err := coordination.NewWorkbookIdentity(root, filepath.Join(root, "build", "Book.xlsm"))
	if err != nil {
		t.Fatal(err)
	}
	held, err := manager.Acquire(t.Context(), coordination.AcquireRequest{Identity: identity, Command: "push", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = held.Release() }()
	var stdout bytes.Buffer
	a := &app{cwd: root, stdout: &stdout, stderr: &bytes.Buffer{}, coordination: manager}
	command := a.rootCommand()
	command.SetArgs([]string{"pack", "--blank", "--out", "independent.xlsm", "--json"})
	err = command.Execute()
	if err != nil {
		t.Fatalf("unrelated configured workbook blocked blank pack: %v %s", err, &stdout)
	}
	if _, err := os.Stat(filepath.Join(root, "independent.xlsm")); err != nil {
		t.Fatal(err)
	}
}
