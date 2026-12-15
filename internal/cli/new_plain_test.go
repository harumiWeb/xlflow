package cli

import (
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

// Exercise the real file workflow even on Windows, without probing Excel.
func TestNewPlainFileRoundTrip(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	hostOS = func() string { return "linux" }
	isWSL = func() bool { return false }
	t.Setenv("XLFLOW_WSL", "0")
	for _, cp := range []uint16{1252, 932} {
		for _, plain := range []bool{false, true} {
			t.Run(fmt.Sprintf("%d/plain=%t", cp, plain), func(t *testing.T) {
				dir := t.TempDir()
				flags := []string{"--code-page", fmt.Sprint(cp), "--with-skill", "--agent", "agents"}
				if plain {
					flags = append(flags, "--plain")
				}
				if _, err := newFileCommandForTest(t, dir, flags...); err != nil {
					t.Fatal(err)
				}
				assertPlainWorkbookPolicy(t, filepath.Join(dir, "build/Book.xlsm"), plain, cp)
				if plain {
					for _, path := range []string{"src/modules/App.bas", "src/modules/Ui.bas", "src/modules/Tests/SampleTests.bas", "src/modules/Xlflow"} {
						if _, err := os.Stat(filepath.Join(dir, path)); !os.IsNotExist(err) {
							t.Fatalf("unexpected plain artifact: %s (%v)", path, err)
						}
					}
				}
				guidance := readNewSource(t, dir, ".agents/skills/xlflow/SKILL.md")
				if !strings.Contains(guidance, "new --plain") {
					t.Fatal("installed guidance lacks dependency policy")
				}
				text := "Café"
				if cp == 932 {
					text = "日本語"
				}
				mainPath := filepath.Join(dir, "src/modules/Main.bas")
				body, err := os.ReadFile(mainPath)
				if err != nil {
					t.Fatal(err)
				}
				if err := os.WriteFile(mainPath, append(body, []byte("\n' "+text+"\n")...), 0o644); err != nil {
					t.Fatal(err)
				}
				if plain {
					for _, args := range [][]string{{"lint"}, {"analyze"}, {"fmt", "--write"}} {
						runNewWorkflowCommand(t, dir, args...)
					}
				}
				for _, args := range [][]string{{"push", "--backend", "file"}, {"pull", "--backend", "file"}, {"pack", "--blank", "--out", "Blank.xlsm"}, {"pack", "--out", "Template.xlsm"}, {"build", "--dry-run"}} {
					runNewWorkflowCommand(t, dir, args...)
				}
				for _, path := range []string{"build/Book.xlsm", "Blank.xlsm", "Template.xlsm"} {
					assertPlainWorkbookPolicy(t, filepath.Join(dir, path), plain, cp)
					project := readPackedProjectForTest(t, filepath.Join(dir, path))
					for _, module := range project.Modules {
						if module.Name == "Main" && !strings.Contains(module.Source, text) {
							t.Fatalf("%s lost %q", path, text)
						}
					}
				}
				cfg, err := config.Load(dir)
				if err != nil {
					t.Fatal(err)
				}
				if plain {
					runNewWorkflowCommand(t, dir, "module", "install")
					runNewWorkflowCommand(t, dir, "push", "--backend", "file")
					project := readPackedProjectForTest(t, filepath.Join(dir, cfg.Excel.Path))
					if len(project.Modules) != 7 {
						t.Fatalf("later install has %d modules", len(project.Modules))
					}
				}
			})
		}
	}
}

func assertPlainWorkbookPolicy(t *testing.T, path string, plain bool, cp uint16) {
	t.Helper()
	project := readPackedProjectForTest(t, path)
	if project.Props.CodePage != cp {
		t.Fatalf("code page = %d, want %d", project.Props.CodePage, cp)
	}
	var names []string
	for _, module := range project.Modules {
		names = append(names, module.Name)
		if plain && strings.Contains(string(module.Source), "Xlflow") {
			t.Fatalf("embedded helper reference in %s: %s", path, module.Name)
		}
	}
	if plain {
		slices.Sort(names)
		if !slices.Equal(names, []string{"Main", "Sheet1", "ThisWorkbook"}) {
			t.Fatalf("%s modules: %v", path, names)
		}
	} else if !slices.Contains(names, "XlflowRuntime") || !slices.Contains(names, "App") {
		t.Fatalf("default modules: %v", names)
	}
}

func TestNewPlainFilePublicationSafety(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	hostOS = func() string { return "linux" }
	isWSL = func() bool { return false }
	t.Setenv("XLFLOW_WSL", "0")
	for _, path := range []string{"xlflow.toml", "build/Book.xlsm", "src/modules/Main.bas", "src/workbook/Sheet1.bas"} {
		t.Run(path, func(t *testing.T) {
			dir := t.TempDir()
			full := filepath.Join(dir, path)
			if err := os.MkdirAll(filepath.Dir(full), 0o755); err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(full, []byte("untouched"), 0o644); err != nil {
				t.Fatal(err)
			}
			env, err := newFileCommandForTest(t, dir, "--plain")
			if output.ExitCode(err) != output.ExitConfig || env.Error == nil || env.Error.Code != "new_failed" {
				t.Fatalf("collision: %+v %v", env, err)
			}
			if readNewSource(t, dir, path) != "untouched" {
				t.Fatal("overwrote existing artifact")
			}
			if path != config.FileName {
				if _, err := os.Stat(filepath.Join(dir, config.FileName)); !os.IsNotExist(err) {
					t.Fatal("partial config publication")
				}
			}
			if stage, err := filepath.Glob(filepath.Join(dir, ".xlflow-new-*")); err != nil || len(stage) != 0 {
				t.Fatalf("leaked stage: %v %v", stage, err)
			}
			if err := os.Remove(full); err != nil {
				t.Fatal(err)
			}
			if _, err := newFileCommandForTest(t, dir, "--plain"); err != nil {
				t.Fatalf("retry: %v", err)
			}
		})
	}
}

func TestNewPlainFileUsesProjectLease(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	hostOS = func() string { return "linux" }
	isWSL = func() bool { return false }
	t.Setenv("XLFLOW_WSL", "0")
	dir := t.TempDir()
	manager, err := coordination.NewManager(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	identity, err := coordination.NewSourceTreeIdentity(dir, dir)
	if err != nil {
		t.Fatal(err)
	}
	lease, err := manager.Acquire(t.Context(), coordination.AcquireRequest{Identity: identity, Command: "init", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceSourceTree})
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = lease.Release() }()
	a := &app{cwd: dir, coordination: manager}
	root := a.rootCommand()
	root.SetArgs([]string{"new", "--plain", "--json"})
	err = root.ExecuteContext(t.Context())
	if output.ExitCode(err) != output.ExitEnvironment {
		t.Fatalf("lease did not block: %v", err)
	}
	if len(directoryNames(t, dir)) != 0 {
		t.Fatal("published files while source lease was held")
	}
}

func TestNewPlainMacFilePolicy(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	hostOS = func() string { return "darwin" }
	isWSL = func() bool { return false }
	t.Setenv("XLFLOW_WSL", "0")
	dir := t.TempDir()
	if _, err := newFileCommandForTest(t, dir, "--plain", "--code-page", "932"); err != nil {
		t.Fatal(err)
	}
	assertPlainWorkbookPolicy(t, filepath.Join(dir, "build/Book.xlsm"), true, 932)
}
