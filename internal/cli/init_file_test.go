package cli

import (
	"bytes"
	"encoding/json"
	"maps"
	"os"
	"path/filepath"
	"runtime"
	"slices"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

func TestInitCapabilitiesFollowHost(t *testing.T) {
	original := isWSL
	t.Cleanup(func() { isWSL = original })
	for _, wsl := range []bool{false, true} {
		isWSL = func() bool { return wsl }
		stdout, err := runBuildCommandForTest(t.TempDir(), "--json", "capabilities")
		if err != nil {
			t.Fatal(err)
		}
		var env struct {
			Capabilities coordination.Capabilities
		}
		if err := json.Unmarshal([]byte(stdout), &env); err != nil {
			t.Fatal(err)
		}
		init := env.Capabilities.Commands["init"]
		wantBackend := "excel"
		if usesFileBackend(hostOS()) {
			wantBackend = "file"
		}
		if init.DefaultBackend != wantBackend || init.RequiresExcel != (wantBackend == "excel") ||
			!init.Backends["excel"].RequiresExcel || init.Backends["file"].RequiresExcel || len(init.Backends) != 2 {
			t.Fatalf("WSL=%t init capabilities = %#v, want %s", wsl, init, wantBackend)
		}
	}
}

func TestNativeLinuxInitSavedWorkbook(t *testing.T) {
	requireNativeLinuxInit(t)
	dir := t.TempDir()
	body := buildPackWorkbookFixture(t, readPackFixture(t, "testdata", "corpus", "p4_form.bin"))
	writePackSourceModule(t, dir, "Original.xlsm", body)
	writePackSourceModule(t, dir, ".gitignore", []byte("local-notes/\n"))
	gitignorePath := filepath.Join(dir, ".gitignore")
	originalGitignore, err := os.Stat(gitignorePath)
	if err != nil {
		t.Fatal(err)
	}
	writePackSourceModule(t, dir, "src/notes.txt", []byte("preserve me"))

	env, err := runNativeLinuxInit(t, dir, "--with-skill", "--agent", "agents")
	if err != nil || env.Workbook != "build/Original.xlsm" || cliObjectMap(env.Pull)["backend"] != "file" {
		t.Fatalf("wrong init result: %#v, %v", env, err)
	}
	cfg, err := config.Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Excel.Path != "build/Original.xlsm" || cfg.UserForm.CodeSource != "sidecar" || cfg.Pack.Blank.CodePage == 0 {
		t.Fatalf("wrong imported configuration: %#v", cfg)
	}
	for _, path := range []string{"Original.xlsm", "build/Original.xlsm"} {
		if !bytes.Equal(body, readFileForTest(t, filepath.Join(dir, path))) {
			t.Fatalf("%s differs from the input workbook", path)
		}
	}
	for _, path := range []string{
		"src/forms/specs/UserForm1.yaml",
		"src/forms/code/UserForm1.bas",
		".agents/skills/xlflow/SKILL.md",
	} {
		readFileForTest(t, filepath.Join(dir, path))
	}
	for _, root := range []string{"modules", "classes", "forms", "workbook"} {
		if info, err := os.Stat(filepath.Join(dir, "src", root)); err != nil || !info.IsDir() {
			t.Fatalf("missing source root %s: %v", root, err)
		}
	}
	if got := readFileForTest(t, gitignorePath); !bytes.HasPrefix(got, []byte("local-notes/\n")) || !bytes.Contains(got, []byte("build/")) {
		t.Fatalf("wrong .gitignore: %s", got)
	}
	if info, err := os.Stat(gitignorePath); err != nil || !os.SameFile(originalGitignore, info) {
		t.Fatalf("init must append to the existing .gitignore: %v", err)
	}
	if got := readFileForTest(t, filepath.Join(dir, "src", "notes.txt")); string(got) != "preserve me" {
		t.Fatalf("pre-existing file changed: %s", got)
	}

	before := readBuildTree(t, dir)
	env, err = runNativeLinuxInit(t, dir)
	if output.ExitCode(err) != output.ExitConfig || env.Error.Code != "init_failed" || !maps.Equal(before, readBuildTree(t, dir)) {
		t.Fatalf("repeat init changed the project or returned the wrong error: %#v", env.Error)
	}
}

func TestNativeLinuxInitRejectsExcelModes(t *testing.T) {
	requireNativeLinuxInit(t)
	for _, args := range [][]string{
		{"Original.xlsm", "--with-module"},
		{"Original.xlsm", "--userform-code-source", "frm"},
		{"Original.xlam"},
		{"Original.xlsb"},
		{"Original.xlsm", "--bridge", "dotnet"},
	} {
		t.Run(strings.Join(args, " "), func(t *testing.T) {
			dir := t.TempDir()
			env, err := runInitArgs(t, dir, args...)
			if output.ExitCode(err) != output.ExitConfig || env.Error.Code != "init_excel_required" || len(directoryNames(t, dir)) != 0 {
				t.Fatalf("unexpected rejection result: %#v, %v", env, err)
			}
		})
	}
}

func TestNativeLinuxInitFailureLeavesRetryableTarget(t *testing.T) {
	requireNativeLinuxInit(t)
	dir := t.TempDir()
	writePackSourceModule(t, dir, "Original.xlsm", []byte("invalid workbook"))
	env, err := runNativeLinuxInit(t, dir)
	if err == nil || env.Error.Code != "pull_vba_project_malformed" || !slices.Equal(directoryNames(t, dir), []string{"Original.xlsm"}) {
		t.Fatalf("malformed workbook left scaffold state: %#v, %v", env, err)
	}

	body := buildPackWorkbookFixture(t, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	writePackSourceModule(t, dir, "Original.xlsm", body)
	for _, collision := range []string{"src/modules/Main.bas", "src/modules/Module1.bas"} {
		writePackSourceModule(t, dir, collision, []byte("pre-existing source"))
		before := readBuildTree(t, dir)
		env, err := runNativeLinuxInit(t, dir)
		if output.ExitCode(err) != output.ExitConfig || env.Error.Code != "init_failed" || !maps.Equal(before, readBuildTree(t, dir)) ||
			!slices.Equal(directoryNames(t, dir), []string{"Original.xlsm", "src"}) {
			t.Fatalf("path collision left scaffold state: %#v, %v", env, err)
		}
		if err := os.Remove(filepath.Join(dir, collision)); err != nil {
			t.Fatal(err)
		}
	}
	if _, err := runNativeLinuxInit(t, dir); err != nil {
		t.Fatalf("retry should succeed: %v", err)
	}
	readFileForTest(t, filepath.Join(dir, "src", "modules", "Module1.bas"))
}

func TestNativeLinuxInitRollsBackLatePublicationFailure(t *testing.T) {
	requireNativeLinuxInit(t)
	dir := t.TempDir()
	body := buildPackWorkbookFixture(t, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	writePackSourceModule(t, dir, "Original.xlsm", body)
	writePackSourceModule(t, dir, ".gitignore/keep.txt", []byte("preserve me"))
	before := readBuildTree(t, dir)
	env, err := runNativeLinuxInit(t, dir)
	if output.ExitCode(err) != output.ExitConfig || env.Error.Code != "init_failed" || !maps.Equal(before, readBuildTree(t, dir)) ||
		!slices.Equal(directoryNames(t, dir), []string{".gitignore", "Original.xlsm"}) {
		t.Fatalf("publication did not roll back: %#v, %v", env, err)
	}
}

func requireNativeLinuxInit(t *testing.T) {
	t.Helper()
	t.Setenv("XLFLOW_WSL", "0")
	if !usesFileBackend(runtime.GOOS) {
		t.Skip("saved-workbook init is enabled only on native Linux")
	}
}

func runNativeLinuxInit(t *testing.T, dir string, options ...string) (output.Envelope, error) {
	t.Helper()
	return runInitArgs(t, dir, append([]string{"Original.xlsm"}, options...)...)
}

func runInitArgs(t *testing.T, dir string, args ...string) (output.Envelope, error) {
	t.Helper()
	stdout, err := runBuildCommandForTest(dir, append([]string{"--json", "init"}, args...)...)
	var env output.Envelope
	if decodeErr := json.Unmarshal([]byte(stdout), &env); decodeErr != nil {
		t.Fatalf("decode init response (%v): %v\n%s", err, decodeErr, stdout)
	}
	if env.Command != "init" || (err != nil && env.Error == nil) {
		t.Fatalf("unexpected init result: %s (%v)", stdout, err)
	}
	return env, err
}

func directoryNames(t *testing.T, dir string) []string {
	t.Helper()
	entries, err := os.ReadDir(dir)
	if err != nil {
		t.Fatal(err)
	}
	names := make([]string, 0, len(entries))
	for _, entry := range entries {
		names = append(names, entry.Name())
	}
	return names
}
