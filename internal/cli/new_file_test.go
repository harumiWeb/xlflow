package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"runtime"
	"slices"
	"strings"
	"sync"
	"testing"
	"unicode/utf8"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

func TestNativeLinuxNewRoundTrip(t *testing.T) {
	requireNativeLinuxNew(t)
	for _, tc := range []struct {
		name, workbook, text string
		flags                []string
		codePage             uint16
	}{
		{name: "default", workbook: "Book.xlsm", text: "Café", codePage: 1252},
		{name: "Japanese", workbook: "Example.xlsm", text: "日本語", flags: []string{"Example", "--code-page", "932", "--with-skill", "--agent", "agents"}, codePage: 932},
	} {
		t.Run(tc.name, func(t *testing.T) {
			dir := t.TempDir()
			env, err := newFileCommandForTest(t, dir, tc.flags...)
			if err != nil {
				t.Fatal(err)
			}
			workbook := "build/" + tc.workbook
			payload, ok := env.Output.(map[string]any)
			if !ok || env.Workbook != workbook || payload["path"] != workbook || payload["backend"] != "file" ||
				payload["code_page"] != float64(tc.codePage) || payload["vbe_validation"] != "not_performed" {
				t.Fatalf("unexpected new result: %#v", env)
			}
			cfg, err := config.Load(dir)
			if err != nil || cfg.Excel.Path != workbook || cfg.Pack.Blank.CodePage != tc.codePage {
				t.Fatalf("config workbook = %q, code page = %d, err = %v", cfg.Excel.Path, cfg.Pack.Blank.CodePage, err)
			}
			assertBlankCodePageGuidance(t, dir)
			if tc.name == "Japanese" {
				if _, err := os.Stat(filepath.Join(dir, ".agents/skills/xlflow/SKILL.md")); err != nil {
					t.Fatal(err)
				}
			}

			bootstrap := t.TempDir()
			runNewWorkflowCommand(t, bootstrap, "init", filepath.Join(dir, workbook))
			assertBlankCodePageGuidance(t, bootstrap)
			imported, err := config.Load(bootstrap)
			if err != nil || imported.Pack.Blank.CodePage != tc.codePage {
				t.Fatalf("init code page = %d, want %d, err = %v", imported.Pack.Blank.CodePage, tc.codePage, err)
			}
			for _, path := range []string{"src/modules/Main.bas", "src/workbook/ThisWorkbook.bas", "src/workbook/Sheet1.bas"} {
				for _, root := range []string{dir, bootstrap} {
					if code := readNewSource(t, root, path); !strings.Contains(code, "Option Explicit") {
						t.Fatalf("%s lacks embedded scaffold: %q", path, code)
					}
				}
			}

			runNewWorkflowCommand(t, dir, "module", "new", "Greeting", "--type", "standard")
			greeting := "src/modules/Greeting.bas"
			code := readNewSource(t, dir, greeting) + "\nPublic Function Message() As String\n    Message = \"" + tc.text + "\"\nEnd Function\n"
			if err := os.WriteFile(filepath.Join(dir, greeting), []byte(code), 0o644); err != nil {
				t.Fatal(err)
			}
			doc := "src/workbook/Sheet1.bas"
			if err := os.WriteFile(filepath.Join(dir, doc), []byte("Option Explicit\n' "+tc.text+"\n"), 0o644); err != nil {
				t.Fatal(err)
			}
			runNewWorkflowCommand(t, dir, "lint")
			runNewWorkflowCommand(t, dir, "push", "--backend", "file")
			runNewWorkflowCommand(t, dir, "pack", "--blank", "--out", "Deliverable.xlsm")
			for _, artifact := range []string{workbook, "Deliverable.xlsm"} {
				extracted := t.TempDir()
				runNewWorkflowCommand(t, extracted, "init", filepath.Join(dir, artifact))
				cfg, err := config.Load(extracted)
				if err != nil || cfg.Pack.Blank.CodePage != tc.codePage {
					t.Fatalf("%s code page = %d, err = %v", artifact, cfg.Pack.Blank.CodePage, err)
				}
				for _, path := range []string{greeting, doc} {
					if got := readNewSource(t, extracted, path); !strings.Contains(got, tc.text) {
						t.Fatalf("%s: %s lost %q: %q", artifact, path, tc.text, got)
					}
				}
			}
		})
	}
}

func assertBlankCodePageGuidance(t *testing.T, root string) {
	t.Helper()
	text := readNewSource(t, root, config.FileName)
	for _, line := range []string{
		"# VBA project code page when generating a blank workbook (`xlflow pack --blank`).",
		"# Native Linux `new --code-page` selects the initial workbook's code page.",
		"# Changing this later does not change a saved workbook's encoding.",
		"# `push --backend file` uses the code page embedded in the existing workbook.",
		"# For a different code page, use `pack --blank` to generate a separate fresh artifact.",
		"# Blank generation requires only ThisWorkbook and Sheet1 document modules;",
		"# it does not convert or replace an arbitrary existing workbook.",
	} {
		if !strings.Contains(text, line+"\n") {
			t.Fatalf("emitted config missing standalone guidance %q", line)
		}
	}
}

func TestNativeLinuxNewRejectsInvalidOptionsBeforeScaffolding(t *testing.T) {
	requireNativeLinuxNew(t)
	for _, tc := range []struct {
		flags []string
		code  string
	}{
		{flags: []string{"Book.xlam"}, code: "new_unsupported_workbook_format"},
		{flags: []string{"Book.xlsb"}, code: "new_unsupported_workbook_format"},
		{flags: []string{"Book.xlsx"}, code: "new_unsupported_workbook_format"},
		{flags: []string{"--bridge", "dotnet"}, code: "new_excel_required"},
		{flags: []string{"--code-page", "42"}, code: "new_unsupported_code_page"},
		{flags: []string{"--code-page", "0"}, code: "new_unsupported_code_page"},
	} {
		t.Run(strings.Join(tc.flags, " "), func(t *testing.T) {
			dir := t.TempDir()
			env, err := newFileCommandForTest(t, dir, tc.flags...)
			if output.ExitCode(err) != output.ExitConfig || env.Error == nil || env.Error.Code != tc.code {
				t.Fatalf("expected %s, got %#v (%v)", tc.code, env, err)
			}
			if got := directoryNames(t, dir); len(got) != 0 {
				t.Fatalf("unexpected paths: %v", got)
			}
		})
	}
}

func TestNativeLinuxNewCollisionsAndRetry(t *testing.T) {
	requireNativeLinuxNew(t)
	for _, tc := range []struct {
		path          string
		symlinkTarget string
		external      bool
	}{
		{path: "xlflow.toml"},
		{path: "build/Book.xlsm"},
		{path: "src/workbook/Sheet1.bas"},
		{path: "src", external: true},
		{path: "build", external: true},
		{path: "build/Book.xlsm", symlinkTarget: "missing.xlsm"},
		{path: ".gitignore", symlinkTarget: "untouched"},
	} {
		t.Run(tc.path+tc.symlinkTarget, func(t *testing.T) {
			dir := t.TempDir()
			path := filepath.Join(dir, tc.path)
			if tc.external {
				tc.symlinkTarget = t.TempDir()
			}
			if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
				t.Fatal(err)
			}
			if tc.symlinkTarget == "" {
				if err := os.WriteFile(path, []byte("untouched"), 0o644); err != nil {
					t.Fatal(err)
				}
			} else if err := os.Symlink(tc.symlinkTarget, path); err != nil {
				t.Fatal(err)
			}
			before := directoryNames(t, dir)
			env, err := newFileCommandForTest(t, dir)
			if output.ExitCode(err) != output.ExitConfig || env.Error == nil || env.Error.Code != "new_failed" {
				t.Fatalf("expected collision, got %#v (%v)", env, err)
			}
			if after := directoryNames(t, dir); !slices.Equal(before, after) {
				t.Fatalf("paths changed from %v to %v", before, after)
			}
			if tc.symlinkTarget == "" {
				if got := readNewSource(t, dir, tc.path); got != "untouched" {
					t.Fatalf("existing file changed: %q", got)
				}
			} else if got, err := os.Readlink(path); err != nil || got != tc.symlinkTarget {
				t.Fatalf("existing symlink changed: %q (%v)", got, err)
			}
			if tc.external && len(directoryNames(t, tc.symlinkTarget)) != 0 {
				t.Fatal("external symlink target changed")
			}
			if err := os.Remove(path); err != nil {
				t.Fatal(err)
			}
			if _, err := newFileCommandForTest(t, dir); err != nil {
				t.Fatalf("retry failed: %v", err)
			}
		})
	}
}

func TestNativeLinuxNewRejectsLegacyHelperCollision(t *testing.T) {
	requireNativeLinuxNew(t)
	dir := t.TempDir()
	const legacyPath = "src/modules/XlflowAssert.bas"
	const legacySource = "Attribute VB_Name = \"XlflowAssert\"\nOption Explicit\n"
	path := filepath.Join(dir, legacyPath)
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, []byte(legacySource), 0o644); err != nil {
		t.Fatal(err)
	}

	env, err := newFileCommandForTest(t, dir)
	if output.ExitCode(err) != output.ExitConfig || env.Error == nil || env.Error.Code != "new_failed" ||
		!strings.Contains(env.Error.Message, legacyPath) {
		t.Fatalf("expected legacy helper collision, got %#v (%v)", env, err)
	}
	for parent, expected := range map[string]string{".": "src", "src": "modules", "src/modules": "XlflowAssert.bas"} {
		if got := directoryNames(t, filepath.Join(dir, parent)); !slices.Equal(got, []string{expected}) {
			t.Fatalf("%s contains partial scaffold: %v", parent, got)
		}
	}
	if got := readNewSource(t, dir, legacyPath); got != legacySource {
		t.Fatalf("legacy helper changed to %q", got)
	}

	if err := os.Remove(path); err != nil {
		t.Fatal(err)
	}
	if _, err := newFileCommandForTest(t, dir); err != nil {
		t.Fatalf("retry failed: %v", err)
	}
	runNewWorkflowCommand(t, dir, "push", "--backend", "file")
	runNewWorkflowCommand(t, dir, "pack", "--blank", "--out", "Deliverable.xlsm")
}

func TestNativeLinuxNewHonorsProjectSourceLease(t *testing.T) {
	requireNativeLinuxNew(t)
	dir := t.TempDir()
	manager, err := coordination.NewManager(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	identity, err := coordination.NewSourceTreeIdentity(dir, dir)
	if err != nil {
		t.Fatal(err)
	}
	lease, err := manager.Acquire(t.Context(), coordination.AcquireRequest{
		Identity: identity, Command: "init", OperationKind: coordination.OperationMutate,
		ResourceScope: coordination.ResourceSourceTree,
	})
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = lease.Release() }()

	stdout := new(bytes.Buffer)
	a := &app{cwd: dir, stdout: stdout, stderr: new(bytes.Buffer), coordination: manager}
	root := a.rootCommand()
	root.SetArgs([]string{"new", "--json"})
	err = root.ExecuteContext(t.Context())
	var env output.Envelope
	if decodeErr := json.Unmarshal(stdout.Bytes(), &env); decodeErr != nil {
		t.Fatal(decodeErr)
	}
	if output.ExitCode(err) != output.ExitEnvironment || env.Error == nil || env.Error.Code != coordination.SourceTreeBusyCode {
		t.Fatalf("expected project source lease contention, got %s (%v)", stdout.String(), err)
	}
	if got := directoryNames(t, dir); len(got) != 0 {
		t.Fatalf("paths published while the source lease was held: %v", got)
	}
}

func TestNativeLinuxNewConcurrentNamesShareProjectLease(t *testing.T) {
	requireNativeLinuxNew(t)
	dir := t.TempDir()
	var wg sync.WaitGroup
	var errs [2]error
	for i, name := range []string{"First", "Second"} {
		wg.Go(func() {
			_, errs[i] = runBuildCommandForTest(dir, "--json", "--wait", "new", name)
		})
	}
	wg.Wait()
	if (errs[0] == nil) == (errs[1] == nil) {
		t.Fatalf("expected exactly one success, got %v", errs)
	}
	files := directoryNames(t, filepath.Join(dir, "build"))
	cfg, err := config.Load(dir)
	if err != nil || len(files) != 1 || cfg.Excel.Path != "build/"+files[0] {
		t.Fatalf("config workbook = %q, build = %v, err = %v", cfg.Excel.Path, files, err)
	}
}

func requireNativeLinuxNew(t *testing.T) {
	t.Helper()
	if !usesFileBackend(runtime.GOOS) {
		t.Skip("requires the Linux CLI")
	}
	originalWSL := isWSL
	t.Cleanup(func() { isWSL = originalWSL })
	t.Setenv("XLFLOW_WSL", "0")
	isWSL = func() bool { return false }
}

func newFileCommandForTest(t *testing.T, dir string, flags ...string) (output.Envelope, error) {
	t.Helper()
	stdout, err := runBuildCommandForTest(dir, append([]string{"--json", "new"}, flags...)...)
	var env output.Envelope
	if decodeErr := json.Unmarshal([]byte(stdout), &env); decodeErr != nil {
		t.Fatalf("decode new response (%v): %v\n%s", err, decodeErr, stdout)
	}
	return env, err
}

func runNewWorkflowCommand(t *testing.T, dir string, args ...string) {
	t.Helper()
	if stdout, err := runBuildCommandForTest(dir, append([]string{"--json"}, args...)...); err != nil {
		t.Fatalf("%v: %v\n%s", args, err, stdout)
	}
}

func readNewSource(t *testing.T, dir, path string) string {
	t.Helper()
	body, err := os.ReadFile(filepath.Join(dir, path))
	if err != nil {
		t.Fatal(err)
	}
	if !utf8.Valid(body) {
		t.Fatalf("invalid UTF-8: %s", path)
	}
	return string(body)
}
