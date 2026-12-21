package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"testing"
	"time"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/excel"
	"github.com/harumiWeb/xlflow/internal/output"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

// Use the production command, preflight, wrapper and admission with a synthetic
// Designer. No bridge process, restore, competing write or shared path is used.
func migrationRoot(t *testing.T, a *app, inspect func(config.Config, string, bool, excel.CommandOptions) (forms.FormSpec, error)) *cobra.Command {
	t.Helper()
	root := a.rootCommand()
	migrate, _, err := root.Find([]string{"form", "migrate"})
	if err != nil {
		t.Fatal(err)
	}
	old, _, err := root.Find([]string{"form", "migrate", "sidecar"})
	if err != nil {
		t.Fatal(err)
	}
	migrate.RemoveCommand(old)
	leaf := a.formMigrateSidecarCommandWithInspect(inspect)
	migrate.AddCommand(leaf)
	a.wrapCoordinatedLeaves(leaf, false)
	return root
}

type migrationTerminalWriter func([]byte) (int, error)

func (f migrationTerminalWriter) Write(b []byte) (int, error) { return f(b) }

func TestMigrationWorkbookExclusionThroughPublication(t *testing.T) {
	for _, mode := range []string{"frm", "sidecar"} {
		for _, canceled := range []bool{false, true} {
			t.Run(fmt.Sprintf("%s/cancel=%v", mode, canceled), func(t *testing.T) {
				a, cfg, original, items := migrationFixture(t, mode)
				other, err := coordination.NewManager(a.coordination.StateDir())
				if err != nil {
					t.Fatal(err)
				}
				id, err := coordination.NewWorkbookIdentity(a.cwd, cfg.Excel.Path)
				if err != nil {
					t.Fatal(err)
				}
				source, err := coordination.NewSourceTreeIdentity(a.cwd, a.cwd)
				if err != nil {
					t.Fatal(err)
				}
				blocked := func(identity coordination.WorkbookIdentity, command coordination.CommandID, kind coordination.OperationKind, scope coordination.ResourceScope) bool {
					grant, e := other.Acquire(t.Context(), coordination.AcquireRequest{Identity: identity, Command: command, OperationKind: kind, ResourceScope: scope})
					if e == nil {
						if e = grant.Release(); e != nil {
							t.Fatal(e)
						}
						return false
					}
					var busy *coordination.BusyError
					if !errors.As(e, &busy) {
						t.Fatal(e)
					}
					return true
				}
				bookBusy := func(command coordination.CommandID) bool {
					kind := coordination.OperationMutate
					if command == "form.migrate.sidecar" {
						kind = coordination.OperationDesigner
					}
					return blocked(id, command, kind, coordination.ResourceWorkbook)
				}
				sourceBusy := func() bool {
					return blocked(source, "type.db.apply-references", coordination.OperationMutate, coordination.ResourceSourceTree)
				}
				var stdout bytes.Buffer
				renders, captures := 0, 0
				capturedChecked, writtenChecked := false, false
				a.stdout = migrationTerminalWriter(func(b []byte) (int, error) {
					renders++
					if bookBusy("rollback") || sourceBusy() {
						t.Fatal("render before reverse release")
					}
					return stdout.Write(b)
				})
				a.stderr = &bytes.Buffer{}
				args := []string{"--json", "form", "migrate", "sidecar", "--overwrite"}
				a.rawArgs = args
				root := migrationRoot(t, a, func(current config.Config, name string, session bool, opts excel.CommandOptions) (forms.FormSpec, error) {
					grant := a.activeLeases.Lease(id)
					if grant == nil || a.excelRunnerForConfig(current).BorrowedLeases.Lease(id) != grant || !bookBusy("rollback") {
						t.Fatal("Designer did not receive the tracked workbook grant")
					}
					// Nested forms also hold a shared ancestor intent on this project.
					if !sourceBusy() {
						t.Fatal("wrong source-before-workbook admission")
					}
					captures++
					return fakeMigrationDesigner(name)
				})
				base, cancel := context.WithCancel(t.Context())
				defer cancel()
				root.SetContext(migrationCancelContext{Context: base, cancel: cancel, shouldCancel: func() bool {
					if captures != 2 {
						return false
					}
					if !capturedChecked {
						capturedChecked = true
						if !bookBusy("rollback") {
							t.Fatal("workbook exclusion lost after capture")
						}
					}
					if _, e := os.Stat(items[0].CodePath); e == nil && !writtenChecked {
						writtenChecked = true
						if !bookBusy("form.migrate.sidecar") {
							t.Fatal("repair exclusion lost after first write")
						}
						return canceled
					}
					return false
				}})
				root.SetArgs(args)
				err = root.Execute()
				if !capturedChecked || !writtenChecked || captures != 2 || renders != 1 || a.activeLeases != nil {
					t.Fatalf("missed milestones or double wrapper: %v %v %d %d %v", capturedChecked, writtenChecked, captures, renders, err)
				}
				var env output.Envelope
				if e := json.Unmarshal(stdout.Bytes(), &env); e != nil {
					t.Fatal(e)
				}
				after, e := os.ReadFile(filepath.Join(a.cwd, config.FileName))
				if e != nil {
					t.Fatal(e)
				}
				if canceled {
					if !errors.Is(err, context.Canceled) || env.Status != output.StatusFailed {
						t.Fatal(err, env)
					}
					migrationNoOutputs(t, items)
				} else if err != nil || env.Status != output.StatusOK {
					t.Fatal(err, env)
				}
				if bytes.Equal(original, after) != (mode == "sidecar" || canceled) {
					t.Fatal("wrong config commit boundary")
				}
				if bookBusy("rollback") || sourceBusy() {
					t.Fatal("lease leaked after command")
				}
			})
		}
	}
}

func TestMigrationAdmissionTerminalAndPreflight(t *testing.T) {
	for _, scenario := range []string{"busy", "wait", "recovery", "invalid-target", "config-changed"} {
		t.Run(scenario, func(t *testing.T) {
			a, cfg, original, items := migrationFixture(t, "frm")
			other, err := coordination.NewManager(a.coordination.StateDir())
			if err != nil {
				t.Fatal(err)
			}
			id, err := coordination.NewWorkbookIdentity(a.cwd, cfg.Excel.Path)
			if err != nil {
				t.Fatal(err)
			}
			var owner *coordination.Lease
			if scenario != "config-changed" {
				owner, err = other.Acquire(t.Context(), coordination.AcquireRequest{Identity: id, Command: "rollback", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceWorkbook})
				if err != nil {
					t.Fatal(err)
				}
				defer func() { _ = owner.Release() }()
			}
			if scenario == "recovery" {
				_, err = owner.PublishRecovery(coordination.RecoveryPublication{Reason: "synthetic-recovery", Operation: "run", ExcelPID: 12345})
				if err != nil {
					t.Fatal(err)
				}
				if err = owner.Release(); err != nil {
					t.Fatal(err)
				}
			}
			var stdout bytes.Buffer
			renders, captures := 0, 0
			a.stdout = migrationTerminalWriter(func(b []byte) (int, error) {
				renders++
				release, e := (&app{cwd: a.cwd, coordination: other}).acquireSavedReferenceLease(migrationCommand(t), a.cwd)
				if e != nil {
					t.Fatal("source held during terminal", e)
				}
				release()
				return stdout.Write(b)
			})
			a.stderr = &bytes.Buffer{}
			args := []string{"--json", "form", "migrate", "sidecar"}
			if scenario == "invalid-target" {
				args = append(args, "not/a/form")
			}
			if scenario == "wait" || scenario == "recovery" {
				args = append(args, "--wait", "--wait-timeout", "2s")
			}
			a.rawArgs = args
			root := migrationRoot(t, a, func(_ config.Config, name string, _ bool, _ excel.CommandOptions) (forms.FormSpec, error) {
				captures++
				if scenario == "config-changed" && captures == 1 {
					migrationWrite(t, filepath.Join(a.cwd, config.FileName), append(bytes.Clone(original), []byte("\n# changed during capture\n")...))
				}
				return fakeMigrationDesigner(name)
			})
			if scenario == "wait" {
				done := make(chan struct{})
				time.AfterFunc(75*time.Millisecond, func() { _ = owner.Release(); close(done) })
				defer func() { <-done }()
			}
			root.SetArgs(args)
			err = root.Execute()
			var env output.Envelope
			if e := json.Unmarshal(stdout.Bytes(), &env); e != nil {
				t.Fatal(e)
			}
			if renders != 1 || a.activeLeases != nil {
				t.Fatal("double render or leaked grant", renders)
			}
			if scenario == "wait" {
				if err != nil || captures != 2 || env.Status != output.StatusOK {
					t.Fatal(err, captures, env)
				}
				return
			}
			want := map[string]string{"busy": coordination.WorkbookBusyCode, "recovery": coordination.WorkbookRecoveryRequiredCode, "invalid-target": "form_migrate_args_invalid", "config-changed": "form_migrate_conflict"}[scenario]
			if err == nil || env.Error == nil || env.Error.Code != want {
				t.Fatal("wrong admission/preflight result", err, env)
			}
			if (captures == 2) != (scenario == "config-changed") {
				t.Fatal("unexpected Designer execution", captures)
			}
			migrationNoOutputs(t, items)
			after, e := os.ReadFile(filepath.Join(a.cwd, config.FileName))
			if e != nil || scenario != "config-changed" && !bytes.Equal(after, original) {
				t.Fatal("failed admission changed config", e)
			}
		})
	}
}

func TestMigrationHierarchyWaitRetainsSources(t *testing.T) {
	for _, mode := range []string{"frm", "sidecar"} {
		t.Run(mode, func(t *testing.T) {
			a, cfg, _, _ := migrationFixture(t, mode)
			other, err := coordination.NewManager(a.coordination.StateDir())
			if err != nil {
				t.Fatal(err)
			}
			book, err := coordination.NewWorkbookIdentity(a.cwd, cfg.Excel.Path)
			if err != nil {
				t.Fatal(err)
			}
			owner, err := other.Acquire(t.Context(), coordination.AcquireRequest{Identity: book, Command: "rollback", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceWorkbook})
			if err != nil {
				t.Fatal(err)
			}
			defer func() {
				if err := owner.Release(); err != nil {
					t.Error(err)
				}
			}()
			waiting, captures := 0, 0
			a.stdout = &bytes.Buffer{}
			a.stderr = migrationTerminalWriter(func(data []byte) (int, error) {
				if bytes.Contains(data, []byte("Waiting up to")) {
					waiting++
					forms, e := coordination.NewSourceTreeIdentity(a.cwd, cfg.Src.Forms)
					if e != nil {
						t.Fatal(e)
					}
					grant, e := other.Acquire(t.Context(), coordination.AcquireRequest{Identity: forms, Command: "pull", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceSourceTree})
					if e == nil {
						_ = grant.Release()
						t.Fatal("forms source released during workbook wait")
					}
					if !errors.Is(e, coordination.ErrSourceTreeBusy) || len(a.migrationSources) == 0 {
						t.Fatal("missing source admission", e)
					}
					if e = owner.Release(); e != nil {
						t.Fatal(e)
					}
				}
				return len(data), nil
			})
			args := []string{"--wait", "--wait-timeout", "2s", "form", "migrate", "sidecar"}
			a.rawArgs = args
			root := migrationRoot(t, a, func(_ config.Config, name string, _ bool, _ excel.CommandOptions) (forms.FormSpec, error) {
				captures++
				return fakeMigrationDesigner(name)
			})
			root.SetArgs(args)
			if err := root.Execute(); err != nil || waiting != 1 || captures != 2 || len(a.migrationSources) != 0 || a.activeLeases != nil {
				t.Fatal("wait command failed or leaked", err, waiting, captures)
			}
		})
	}
}
