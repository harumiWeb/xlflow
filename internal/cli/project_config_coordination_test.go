package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

func migrationFixture(t *testing.T, mode string) (*app, config.Config, []byte, []formMigrationFile) {
	t.Helper()
	root := t.TempDir()
	cfg := config.Default()
	cfg.UserForm.CodeSource = mode
	if err := config.Write(filepath.Join(root, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"Alpha", "Beta"} {
		body := "VERSION 5.00\nBegin VB.UserForm " + name + "\nEnd\nAttribute VB_Name = \"" + name + "\"\n\nOption Explicit\n"
		migrationWrite(t, filepath.Join(root, "src", "forms", name+".frm"), []byte(body))
	}
	migrationWrite(t, filepath.Join(root, cfg.Excel.Path), []byte("synthetic workbook timestamp control"))
	future := time.Now().Add(time.Hour)
	if err := os.Chtimes(filepath.Join(root, cfg.Excel.Path), future, future); err != nil {
		t.Fatal(err)
	}
	manager, err := coordination.NewManager(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	a := &app{cwd: root, coordination: manager}
	cfg, err = config.Load(root)
	if err != nil {
		t.Fatal(err)
	}
	items, err := a.prepareUserFormSidecarMigrationWithInspect(cfg, "", false, fakeMigrationDesigner)
	if err != nil {
		t.Fatal(err)
	}
	original, err := os.ReadFile(filepath.Join(root, config.FileName))
	if err != nil {
		t.Fatal(err)
	}
	return a, cfg, original, items
}

func fakeMigrationDesigner(name string) (forms.FormSpec, error) {
	return forms.FormSpec{SchemaVersion: 1, Kind: "xlflow.userform", Basis: "designer", CoordinateSystem: "parent-relative", Form: forms.FormSpecForm{Name: name}, Controls: []forms.FormSpecControl{}, Warnings: []forms.FormSpecWarning{}}, nil
}

func migrationWrite(t *testing.T, path string, body []byte) {
	t.Helper()
	if err := os.MkdirAll(filepath.Dir(path), 0700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, body, 0600); err != nil {
		t.Fatal(err)
	}
}

func migrationCommand(t *testing.T) *cobra.Command {
	t.Helper()
	cmd := &cobra.Command{}
	cmd.SetContext(t.Context())
	return cmd
}

func migrationNoOutputs(t *testing.T, items []formMigrationFile) {
	t.Helper()
	for _, item := range items {
		for _, path := range []string{item.CodePath, item.SpecPath} {
			if _, err := os.Lstat(path); !os.IsNotExist(err) {
				t.Fatalf("unexpected output %s: %v", path, err)
			}
		}
	}
}

func TestProjectConfigLeaseSerializesBothWriters(t *testing.T) {
	a, cfg, original, items := migrationFixture(t, "frm")
	otherManager, err := coordination.NewManager(a.coordination.StateDir())
	if err != nil {
		t.Fatal(err)
	}
	b := &app{cwd: a.cwd, coordination: otherManager}
	cmd := migrationCommand(t)
	apply := func() (func(), error) { return a.acquireSavedReferenceLease(cmd, a.cwd) }
	migrate := func() (func(), error) { return b.acquireProjectConfigLease(cmd, b.cwd, "form.migrate.sidecar") }
	for _, reverse := range []bool{false, true} {
		first, second := apply, migrate
		if reverse {
			first, second = second, first
		}
		release, err := first()
		if err != nil {
			t.Fatal(err)
		}
		other, err := second()
		if err == nil {
			other()
			release()
			t.Fatal("both configuration writers admitted")
		}
		if !errors.Is(err, coordination.ErrSourceTreeBusy) {
			t.Fatal(err)
		}
		release()
		other, err = second()
		if err != nil {
			t.Fatal(err)
		}
		other()
	}
	// Exercise the actual migration boundary while a private apply lease is held.
	release, err := apply()
	if err != nil {
		t.Fatal(err)
	}
	_, _, _, err = b.commitPreparedSidecars(cmd, original, cfg, "", items, false)
	release()
	if !errors.Is(err, coordination.ErrSourceTreeBusy) {
		t.Fatal(err)
	}
	migrationNoOutputs(t, items)
	// Lexical aliases share the same key; an unrelated root remains independent.
	release, err = apply()
	if err != nil {
		t.Fatal(err)
	}
	alias := a.cwd + string(os.PathSeparator) + "."
	if other, err := b.acquireProjectConfigLease(cmd, alias, "form.migrate.sidecar"); err == nil {
		other()
		t.Fatal("configuration-parent alias bypassed admission")
	}
	other, err := b.acquireProjectConfigLease(cmd, t.TempDir(), "form.migrate.sidecar")
	if err != nil {
		t.Fatal(err)
	}
	other()
	release()
}

func TestPreparedSidecarsEndDesignerWorkbookLeaseBeforeSourceAdmission(t *testing.T) {
	a, cfg, original, _ := migrationFixture(t, "frm")
	cmd := migrationCommand(t)
	id, err := coordination.NewWorkbookIdentity(a.cwd, cfg.Excel.Path)
	if err != nil {
		t.Fatal(err)
	}
	book, err := a.coordination.Acquire(t.Context(), coordination.AcquireRequest{Identity: id, Command: "form.migrate.sidecar", OperationKind: coordination.OperationDesigner, ResourceScope: coordination.ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = book.Release() }()
	a.activeLeases = coordination.NewLeaseSet(book)
	inspections := 0
	items, err := a.prepareUserFormSidecarMigrationWithInspect(cfg, "", false, func(name string) (forms.FormSpec, error) {
		inspections++
		// No source lease is held while the synthetic Designer snapshot is read.
		release, err := a.acquireSavedReferenceLease(cmd, a.cwd)
		if err != nil {
			t.Fatal(err)
		}
		release()
		return fakeMigrationDesigner(name)
	})
	if err != nil {
		t.Fatal(err)
	}
	acquired := 0
	_, _, _, err = a.commitPreparedSidecarsWithAcquire(cmd, original, cfg, "", items, false, func(cmd *cobra.Command, root string, command coordination.CommandID) (func(), error) {
		acquired++
		probe, err := a.coordination.Probe(t.Context(), id)
		if err != nil || probe.Busy || inspections != 2 || root != a.cwd || command != "form.migrate.sidecar" {
			t.Fatalf("reverse nested lease or wrong scope: %+v %v", probe, err)
		}
		return a.acquireProjectConfigLease(cmd, root, command)
	})
	if err != nil || acquired != 1 {
		t.Fatalf("commit: %v acquisitions=%d", err, acquired)
	}
}

func TestPreparedSidecarsRevalidateInputsBeforeGeneration(t *testing.T) {
	for _, scenario := range []string{"config-bytes", "code", "form-header", "candidate", "frx-path", "spec-conflict", "code-conflict", "encoding", "stale-workbook"} {
		t.Run(scenario, func(t *testing.T) {
			a, cfg, original, items := migrationFixture(t, "frm")
			configPath := filepath.Join(a.cwd, config.FileName)
			frm, err := os.ReadFile(items[0].FRMPath)
			if err != nil {
				t.Fatal(err)
			}
			switch scenario {
			case "config-bytes":
				migrationWrite(t, configPath, append(bytes.Clone(original), []byte("\n# concurrent authored scope\n")...))
			case "code":
				migrationWrite(t, items[0].FRMPath, bytes.ReplaceAll(frm, []byte("Option Explicit"), []byte("Option Explicit\nPrivate Sub Changed()\nEnd Sub")))
			case "form-header":
				migrationWrite(t, items[0].FRMPath, bytes.ReplaceAll(frm, []byte(`VB_Name = "Alpha"`), []byte(`VB_Name = "Changed"`)))
			case "candidate":
				migrationWrite(t, filepath.Join(a.cwd, "src/forms/Gamma.frm"), bytes.ReplaceAll(frm, []byte("Alpha"), []byte("Gamma")))
			case "frx-path":
				migrationWrite(t, strings.TrimSuffix(items[0].FRMPath, ".frm")+".frx", []byte("synthetic path-presence control"))
			case "spec-conflict":
				migrationWrite(t, items[0].SpecPath, []byte("authored spec"))
			case "code-conflict":
				migrationWrite(t, items[0].CodePath, []byte("authored code"))
			case "encoding":
				migrationWrite(t, filepath.Join(a.cwd, "src/modules/Invalid.bas"), []byte{0xff})
			case "stale-workbook":
				old := time.Now().Add(-time.Hour)
				if err := os.Chtimes(filepath.Join(a.cwd, cfg.Excel.Path), old, old); err != nil {
					t.Fatal(err)
				}
			}
			before, err := os.ReadFile(configPath)
			if err != nil {
				t.Fatal(err)
			}
			_, _, _, err = a.commitPreparedSidecars(migrationCommand(t), original, cfg, "", items, false)
			if !errors.Is(err, errFormMigrateConflict) {
				t.Fatalf("expected bounded conflict, got %v", err)
			}
			after, _ := os.ReadFile(configPath)
			if !bytes.Equal(before, after) {
				t.Fatal("failed migration changed config")
			}
			for _, item := range items {
				for _, path := range []string{item.CodePath, item.SpecPath} {
					body, err := os.ReadFile(path)
					if path == items[0].SpecPath && scenario == "spec-conflict" {
						if err != nil || string(body) != "authored spec" {
							t.Fatal("authored spec changed")
						}
					} else if path == items[0].CodePath && scenario == "code-conflict" {
						if err != nil || string(body) != "authored code" {
							t.Fatal("authored code changed")
						}
					} else if !os.IsNotExist(err) {
						t.Fatalf("generated before validation: %s %v", path, err)
					}
				}
			}
		})
	}
}

func TestPreparedSidecarsReleaseWarningsAndCommitBoundary(t *testing.T) {
	for _, scenario := range []string{"success", "failure", "cancel-after-commit", "unsupported-project"} {
		t.Run(scenario, func(t *testing.T) {
			a, cfg, original, items := migrationFixture(t, "frm")
			var stdout bytes.Buffer
			a.stdout, a.stderr, a.json = &stdout, &bytes.Buffer{}, true
			ctx, cancel := context.WithCancel(t.Context())
			defer cancel()
			cmd := migrationCommand(t)
			cmd.SetContext(ctx)
			calls, releases := 0, 0
			_, _, _, err := a.commitPreparedSidecarsWithAcquire(cmd, original, cfg, "", items, false, func(cmd *cobra.Command, root string, command coordination.CommandID) (func(), error) {
				calls++
				if root != a.cwd || command != "form.migrate.sidecar" {
					t.Fatal("wrong source key")
				}
				if scenario == "unsupported-project" {
					return nil, errors.New("injected unsupported common project volume; no local fallback")
				}
				if scenario == "failure" {
					cancel()
				}
				return func() {
					releases++
					if stdout.Len() != 0 {
						t.Fatal("lease released after terminal rendering")
					}
					a.configWarnings = append(a.configWarnings, map[string]any{"code": "coordination_cleanup_failed", "marker": "local-fake-marker", "message": "injected release warning"})
					if scenario == "cancel-after-commit" {
						cancel()
					}
				}, nil
			})
			wantSuccess := scenario == "success" || scenario == "cancel-after-commit"
			if (err == nil) != wantSuccess || calls != 1 {
				t.Fatalf("result %v calls=%d", err, calls)
			}
			if err != nil {
				_ = a.writeFailure("form migrate sidecar", output.ExitEnvironment, "form_migrate_failed", err)
			} else {
				_ = a.write(output.New("form migrate sidecar"), output.ExitSuccess)
			}
			var env output.Envelope
			if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
				t.Fatal(err)
			}
			wantReleases := 1
			if scenario == "unsupported-project" {
				wantReleases = 0
			}
			warnings, _ := json.Marshal(env.Warnings)
			if releases != wantReleases || bytes.Count(warnings, []byte("coordination_cleanup_failed")) != wantReleases {
				t.Fatalf("release/warnings %d/%s", releases, warnings)
			}
			after, _ := os.ReadFile(filepath.Join(a.cwd, config.FileName))
			if wantSuccess {
				loaded, err := config.Load(a.cwd)
				if err != nil || loaded.UserForm.CodeSource != "sidecar" || env.Status != output.StatusOK {
					t.Fatalf("committed result lost: %+v %v", env, err)
				}
				for _, item := range items {
					for _, path := range []string{item.CodePath, item.SpecPath} {
						if _, err := os.Stat(path); err != nil {
							t.Fatal("committed artifact rolled back", err)
						}
					}
				}
			} else {
				if !bytes.Equal(after, original) || env.Status != output.StatusFailed {
					t.Fatal("failed operation changed original/result")
				}
				migrationNoOutputs(t, items)
			}
		})
	}
}

type migrationCancelContext struct {
	context.Context
	cancel       context.CancelFunc
	shouldCancel func() bool
}

func (c migrationCancelContext) Err() error {
	if c.shouldCancel() {
		c.cancel()
	}
	return c.Context.Err()
}

func TestPreparedSidecarsCancelRestoresMultipleArtifacts(t *testing.T) {
	for _, overwrite := range []bool{false, true} {
		for limit := 1; limit <= 4; limit++ {
			t.Run(fmt.Sprintf("overwrite=%v/after=%d", overwrite, limit), func(t *testing.T) {
				a, cfg, original, items := migrationFixture(t, "frm")
				old := map[string][]byte{}
				for _, item := range items {
					for _, path := range []string{item.CodePath, item.SpecPath} {
						if overwrite {
							old[path] = []byte("# previous authored artifact\n")
							migrationWrite(t, path, old[path])
						} else {
							old[path] = nil
						}
					}
				}
				base, cancel := context.WithCancel(t.Context())
				defer cancel()
				ctx := migrationCancelContext{Context: base, cancel: cancel, shouldCancel: func() bool {
					changed := 0
					for path, before := range old {
						after, err := os.ReadFile(path)
						if err == nil && !bytes.Equal(before, after) {
							changed++
						}
					}
					return changed >= limit
				}}
				cmd := migrationCommand(t)
				cmd.SetContext(ctx)
				_, _, _, err := a.commitPreparedSidecars(cmd, original, cfg, "", items, overwrite)
				if !errors.Is(err, context.Canceled) {
					t.Fatal(err)
				}
				for path, before := range old {
					after, err := os.ReadFile(path)
					if overwrite {
						if err != nil || !bytes.Equal(before, after) {
							t.Fatal("rollback did not restore", path, err)
						}
					} else if !os.IsNotExist(err) {
						t.Fatal("rollback leaked artifact", path, err)
					}
				}
				after, _ := os.ReadFile(filepath.Join(a.cwd, config.FileName))
				if !bytes.Equal(original, after) {
					t.Fatal("canceled migration switched config")
				}
			})
		}
	}
}

func TestPreparedSidecarsOverwriteAndAlreadySidecarRepair(t *testing.T) {
	for _, mode := range []string{"frm", "sidecar"} {
		t.Run(mode, func(t *testing.T) {
			a, cfg, original, items := migrationFixture(t, mode)
			for _, item := range items {
				migrationWrite(t, item.CodePath, []byte("Option Explicit\n"))
				migrationWrite(t, item.SpecPath, []byte("previous spec"))
			}
			_, _, _, err := a.commitPreparedSidecars(migrationCommand(t), original, cfg, "", items, false)
			if !errors.Is(err, errFormMigrateConflict) {
				t.Fatal(err)
			}
			calls := 0
			created, updated, skipped, err := a.commitPreparedSidecarsWithAcquire(migrationCommand(t), original, cfg, "", items, true, func(cmd *cobra.Command, root string, id coordination.CommandID) (func(), error) {
				calls++
				if mode == "sidecar" {
					return nil, errors.New("repair must not request config admission")
				}
				return a.acquireProjectConfigLease(cmd, root, id)
			})
			if err != nil || len(created) != 0 || len(skipped) != 2 {
				t.Fatalf("%v %v %v %v", created, updated, skipped, err)
			}
			after, _ := os.ReadFile(filepath.Join(a.cwd, config.FileName))
			if mode == "sidecar" {
				if calls != 0 || !bytes.Equal(original, after) || stringSliceContains(updated, config.FileName) {
					t.Fatal("repair rewrote config or required new admission")
				}
			} else if calls != 1 || !stringSliceContains(updated, config.FileName) {
				t.Fatal("switch missing config lease/update")
			}
		})
	}
}

func TestPreparedSidecarsPreserveBridgeOverrideException(t *testing.T) {
	for _, override := range []bool{false, true} {
		t.Run(fmt.Sprint(override), func(t *testing.T) {
			a, cfg, _, items := migrationFixture(t, "frm")
			cfg.Excel.Bridge = "invalid-test-mode"
			path := filepath.Join(a.cwd, config.FileName)
			if err := os.Remove(path); err != nil {
				t.Fatal(err)
			}
			if err := config.Write(path, cfg); err != nil {
				t.Fatal(err)
			}
			current, err := config.LoadAllowInvalidExcelBridge(a.cwd)
			if err != nil {
				t.Fatal(err)
			}
			original, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			if override {
				a.bridge = "auto"
			}
			_, _, _, err = a.commitPreparedSidecars(migrationCommand(t), original, current, "", items, false)
			if override {
				loaded, loadErr := config.LoadAllowInvalidExcelBridge(a.cwd)
				if err != nil || loadErr != nil || loaded.UserForm.CodeSource != "sidecar" || loaded.Excel.Bridge != cfg.Excel.Bridge {
					t.Fatalf("override exception lost: %v %v", err, loadErr)
				}
			} else {
				if !errors.Is(err, config.ErrInvalidExcelBridge) {
					t.Fatal(err)
				}
				migrationNoOutputs(t, items)
				after, _ := os.ReadFile(path)
				if !bytes.Equal(original, after) {
					t.Fatal("invalid config was rewritten")
				}
			}
		})
	}
}

func TestProjectConfigWritersRejectStaleSnapshotsAndRetainBothSelections(t *testing.T) {
	a, cfg, original, items := migrationFixture(t, "frm")
	workbook := savedReferenceWorkbook(t, a.cwd)
	var stdout bytes.Buffer
	a.stdout, a.stderr, a.json = &stdout, &bytes.Buffer{}, true
	inspect := a.rootCommand()
	args := []string{"inspect", "references", "--path", workbook, "--json"}
	if checkReferenceFileWrites() == nil {
		args = append(args, "--out", "review.json")
	}
	inspect.SetArgs(args)
	if err := inspect.ExecuteContext(t.Context()); err != nil {
		t.Fatal(err)
	}
	if checkReferenceFileWrites() != nil {
		stdout.Reset()
		cmd := a.typeDBApplyReferencesCommand()
		cmd.SilenceErrors, cmd.SilenceUsage = true, true
		cmd.SetArgs([]string{"--inventory", "review.json"})
		if err := cmd.ExecuteContext(t.Context()); err == nil || !strings.Contains(stdout.String(), "saved_references_apply_unsupported") {
			t.Fatal("platform refusal lost")
		}
		migrationNoOutputs(t, items)
		return
	}
	stdout.Reset()
	cmd := a.typeDBApplyReferencesCommand()
	cmd.SetArgs([]string{"--inventory", "review.json"})
	if err := cmd.ExecuteContext(t.Context()); err != nil {
		t.Fatalf("apply: %v %s", err, stdout.String())
	}
	path := filepath.Join(a.cwd, config.FileName)
	afterApply, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	_, _, _, err = a.commitPreparedSidecars(migrationCommand(t), original, cfg, "", items, false)
	if !errors.Is(err, errFormMigrateConflict) {
		t.Fatal("stale migration accepted", err)
	}
	migrationNoOutputs(t, items)
	loaded, err := config.Load(a.cwd)
	if err != nil || len(loaded.Semantic.References) != 2 {
		t.Fatal("apply selection missing", err)
	}
	info, err := os.Lstat(path)
	if err != nil {
		t.Fatal(err)
	}
	_, security, err := readReferenceConfig(path, info, readReferenceFile)
	if err != nil {
		t.Fatal(err)
	}
	_, _, _, err = a.commitPreparedSidecars(migrationCommand(t), afterApply, loaded, "", items, false)
	if err != nil {
		t.Fatal(err)
	}
	loaded, err = config.Load(a.cwd)
	if err != nil || loaded.UserForm.CodeSource != "sidecar" || len(loaded.Semantic.References) != 2 {
		t.Fatal("migration discarded semantic scope", err)
	}
	release, err := a.acquireSavedReferenceLease(migrationCommand(t), a.cwd)
	if err != nil {
		t.Fatal(err)
	}
	err = publishReferenceConfigWithSecurity(migrationCommand(t), path, afterApply, afterApply, info, security, readReferenceFile)
	release()
	if err == nil {
		t.Fatal("stale apply snapshot discarded sidecar selection")
	}
	loaded, err = config.Load(a.cwd)
	if err != nil || loaded.UserForm.CodeSource != "sidecar" || len(loaded.Semantic.References) != 2 {
		t.Fatal("stale apply changed either selection", err)
	}
}
