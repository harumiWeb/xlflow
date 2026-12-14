package excel

import (
	"encoding/json"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	excelbridge "github.com/harumiWeb/xlflow/internal/excel/bridge"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/pack"
)

func TestCanonicalPushPreservesPrepareCleanupWarningsOnEveryLaterReturn(t *testing.T) {
	for _, stage := range []string{"missing", "compile-failed", "imported"} {
		t.Run(stage, func(t *testing.T) {
			original := bridgeProviderForMode
			t.Cleanup(func() { bridgeProviderForMode = original })
			imported := false
			bridgeProviderForMode = func(_ string, mode excelbridge.Mode) excelbridge.Provider {
				return callbackBridgeProvider{name: string(mode), responseFunc: func(req excelbridge.Request) excelbridge.Response {
					if req.Args["Phase"] == "prepare" {
						if stage != "missing" {
							body := []byte("invalid workbook")
							if stage == "imported" {
								var err error
								body, _, err = pack.BuildBlankWorkbook([]pack.SourceModule{{Name: "ThisWorkbook", Type: pack.ModuleTypeDocument, Source: "Option Explicit\n"}, {Name: "Sheet1", Type: pack.ModuleTypeDocument, Source: "Option Explicit\n"}}, pack.BlankOptions{})
								if err != nil {
									t.Fatal(err)
								}
							}
							if err := os.WriteFile(req.Args["PreparedWorkbookPath"], body, 0600); err != nil {
								t.Fatal(err)
							}
						}
						return excelbridge.Response{Stdout: []byte(`{"protocol_version":1,"status":"ok","command":"push","warnings":[{"code":"coordination_cleanup_failed","marker":"prepare-reader.json","message":"injected cleanup"}]}`)}
					}
					imported = true
					return excelbridge.Response{Stdout: []byte(`{"protocol_version":1,"status":"ok","command":"push","output":{"publication":"atomic_replace"}}`)}
				}}
			}
			env, code, err := (Runner{RootDir: t.TempDir(), BridgeMode: "dotnet"}).pushCanonicalForms(config.Default(), PushOptions{}, nil, nil)
			if err != nil {
				t.Fatal(err)
			}
			body, _ := json.Marshal(env.Warnings)
			if !strings.Contains(string(body), "prepare-reader.json") {
				t.Fatalf("prepare warning lost: %s", body)
			}
			if stage == "imported" {
				if !imported || code != output.ExitSuccess || env.Status != output.StatusOK {
					t.Fatalf("completed publication lost: %+v %d", env, code)
				}
			} else if imported || code == output.ExitSuccess {
				t.Fatalf("unexpected import: %+v %d", env, code)
			}
		})
	}
}

func TestProcessCleanupRetainsWarningWhenRecoveryEntryChangedBeforeInspection(t *testing.T) {
	if runtime.GOOS != "windows" {
		t.Skip("Windows recovery admission")
	}
	manager, err := coordination.NewDefaultManager()
	if err != nil {
		t.Fatal(err)
	}
	root := t.TempDir()
	id, err := coordination.NewWorkbookIdentity(root, "Book.xlsm")
	if err != nil {
		t.Fatal(err)
	}
	lease, err := manager.Acquire(t.Context(), coordination.AcquireRequest{Identity: id, Command: "run", OperationKind: coordination.OperationExecute, ResourceScope: coordination.ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	if _, err := lease.PublishRecovery(coordination.RecoveryPublication{Reason: "test", Operation: "run", ExcelPID: 24680}); err != nil {
		t.Fatal(err)
	}
	if err := lease.Release(); err != nil {
		t.Fatal(err)
	}
	oldState, oldProvider := processRecoveryState, bridgeProviderForMode
	t.Cleanup(func() {
		processRecoveryState = oldState
		bridgeProviderForMode = oldProvider
		_ = os.Remove(lease.CommonMarker())
		_ = os.Remove(filepath.Join(manager.StateDir(), id.LockID+".recovery.json"))
	})
	processRecoveryState = func(current *coordination.Lease) (coordination.RecoveryState, error) {
		if err := os.WriteFile(current.CommonMarker(), []byte(`{"token":"foreign","key":"foreign"}`), 0600); err != nil {
			t.Fatal(err)
		}
		return coordination.RecoveryState{}, nil // another recovery cleared the listed generation
	}
	bridgeProviderForMode = func(_ string, mode excelbridge.Mode) excelbridge.Provider {
		return trackingBridgeProvider{name: string(mode), supports: true, response: excelbridge.Response{Stdout: []byte(`{"protocol_version":1,"status":"ok","command":"process","process":{"results":[]}}`)}}
	}
	env, code, err := (Runner{RootDir: root, BridgeMode: "dotnet", Coordination: manager}).ProcessCleanup(ProcessCleanupOptions{PID: 24680})
	body, _ := json.Marshal(env.Warnings)
	if err != nil || code != 0 || !strings.Contains(string(body), "coordination_cleanup_failed") || !strings.Contains(string(body), "marker") {
		t.Fatalf("skipped entry lost cleanup warning: %+v %v", env, err)
	}
	if _, err := os.Stat(lease.CommonMarker()); err != nil {
		t.Fatal("foreign marker removed", err)
	}
}

func TestProcessCleanupCommonAdmissionAppliesOnlyToMatchingRecoveryPID(t *testing.T) {
	if runtime.GOOS != "windows" {
		t.Skip("Windows process recovery")
	}
	m, err := coordination.NewDefaultManager()
	if err != nil {
		t.Fatal(err)
	}
	root := t.TempDir()
	id, err := coordination.NewWorkbookIdentity(root, "Book.xlsm")
	if err != nil {
		t.Fatal(err)
	}
	lease, err := m.Acquire(t.Context(), coordination.AcquireRequest{Identity: id, Command: "run", OperationKind: coordination.OperationExecute, ResourceScope: coordination.ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	if _, err := lease.PublishRecovery(coordination.RecoveryPublication{Reason: "uncertain test", Operation: "run", ExcelPID: 24680}); err != nil {
		t.Fatal(err)
	}
	lease.RetainCommon()
	if err := lease.Release(); err != nil {
		t.Fatal(err)
	}
	old := bridgeProviderForMode
	t.Cleanup(func() {
		bridgeProviderForMode = old
		_ = os.Remove(lease.CommonMarker())
		_ = os.Remove(filepath.Join(m.StateDir(), id.LockID+".recovery.json"))
	})
	calls := 0
	bridgeProviderForMode = func(_ string, mode excelbridge.Mode) excelbridge.Provider {
		return trackingBridgeProvider{name: string(mode), supports: true, callCount: &calls, response: excelbridge.Response{Stdout: []byte(`{"protocol_version":1,"status":"ok","command":"process"}`)}}
	}
	runner := Runner{RootDir: root, Coordination: m, BridgeMode: "dotnet"}
	env, _, err := runner.ProcessCleanup(ProcessCleanupOptions{PID: 24680})
	if err != nil || env.Error == nil || env.Error.Code != coordination.WorkbookBusyCode || calls != 0 {
		t.Fatalf("matching PID bypassed quarantine: %+v calls=%d %v", env, calls, err)
	}
	env, code, err := runner.ProcessCleanup(ProcessCleanupOptions{PID: 24681})
	if err != nil || code != 0 || calls != 1 {
		t.Fatalf("unmatched PID did not follow process-only contract: %+v calls=%d %v", env, calls, err)
	}
	if _, err := os.Stat(lease.CommonMarker()); err != nil {
		t.Fatal("process-only action removed common token", err)
	}
}
