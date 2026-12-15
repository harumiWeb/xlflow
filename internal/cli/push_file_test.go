package cli

import (
	"bytes"
	"encoding/json"
	"errors"
	"os"
	"path/filepath"
	"runtime"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/filepush"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/compiler"
	"github.com/harumiWeb/xlflow/internal/workbookuse"
)

func stubClosedWorkbook(t *testing.T) {
	t.Helper()
	if runtime.GOOS != "windows" {
		return
	}
	t.Cleanup(stubWorkbookUseDetector(t, workbookuse.State{}))
}

func writePushSourceTree(t *testing.T, dir string) {
	t.Helper()
	writePackSourceModule(t, dir, filepath.Join("src", "modules", "Module1.bas"), readPackFixture(t, "testdata", "disk", "p1", "modules", "Module1.bas"))
	writePackSourceModule(t, dir, filepath.Join("src", "classes", "Class1.cls"), readPackFixture(t, "testdata", "disk", "p1", "classes", "Class1.cls"))
	writePackSourceModule(t, dir, filepath.Join("src", "workbook", "Sheet1.bas"), readPackFixture(t, "testdata", "disk", "p1", "workbook", "Sheet1.bas"))
	writePackSourceModule(t, dir, filepath.Join("src", "workbook", "ThisWorkbook.bas"), readPackFixture(t, "testdata", "disk", "p1", "workbook", "ThisWorkbook.bas"))
}

func TestLinuxDefaults(t *testing.T) {
	for _, tc := range []struct {
		name string
		os   string
		wsl  bool
		want bool
	}{
		{name: "native Linux", os: "linux", want: true},
		{name: "WSL", os: "linux", wsl: true, want: true},
		{name: "Windows", os: "windows"},
		{name: "Darwin", os: "darwin", want: true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			if got := usesFileBackend(tc.os); got != tc.want {
				t.Fatalf("isNativeLinux(%q, %t) = %t, want %t", tc.os, tc.wsl, got, tc.want)
			}
		})
	}
}

func TestPushRejectsInvalidBackendAndSessionCombos(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	for _, args := range [][]string{
		{"push", "--backend", "bogus"},
		{"push", "--backend="},
		{"push", "--backend", "auto"},
		{"push", "--backend", "file", "--session"},
		{"push", "--backend", "file", "--no-save"},
	} {
		stdout, err := runBuildCommandForTest(dir, append([]string{"--json"}, args...)...)
		if err == nil || output.ExitCode(err) != output.ExitConfig || jsonErrorCode(t, stdout) != "push_args_invalid" {
			t.Fatalf("%v: stdout=%s err=%v", args, stdout, err)
		}
	}
}

func TestPushPreserveDesignerRejectsExcelBackendsBeforeConfigLoad(t *testing.T) {
	for _, args := range [][]string{
		{"push", "--backend", "excel", "--preserve-designer"},
	} {
		dir := t.TempDir()
		stdout, err := runBuildCommandForTest(dir, append([]string{"--json"}, args...)...)
		if err == nil || output.ExitCode(err) != output.ExitConfig || jsonErrorCode(t, stdout) != "push_args_invalid" {
			t.Fatalf("%v: stdout=%s err=%v", args, stdout, err)
		}
		if _, statErr := os.Stat(filepath.Join(dir, config.FileName)); !errors.Is(statErr, os.ErrNotExist) {
			t.Fatalf("%v was not rejected before config loading: %v", args, statErr)
		}
	}
}

func TestNativeLinuxDefaultPushWritesSavedWorkbook(t *testing.T) {
	if !usesFileBackend(runtime.GOOS) {
		t.Skip("native Linux default")
	}
	originalWSL := isWSL
	t.Cleanup(func() { isWSL = originalWSL })
	t.Setenv("XLFLOW_WSL", "0")
	isWSL = func() bool { return false }

	dir := t.TempDir()
	writePackConfig(t, dir)
	writePushSourceTree(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	workbook := filepath.Join(dir, "build", "Book.xlsm")
	before, err := os.ReadFile(workbook)
	if err != nil {
		t.Fatal(err)
	}
	for _, flag := range []string{"--session", "--no-save"} {
		stdout, err := runBuildCommandForTest(dir, "push", flag, "--json")
		if output.ExitCode(err) != output.ExitConfig || jsonErrorCode(t, stdout) != "push_args_invalid" {
			t.Fatalf("push %s: %v\n%s", flag, err, stdout)
		}
	}
	if current, err := os.ReadFile(workbook); err != nil || !bytes.Equal(current, before) {
		t.Fatalf("workbook changed after invalid push: %v", err)
	}
	if _, err := os.Stat(filepath.Join(dir, ".xlflow", "backups")); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("backup directory created after invalid push: %v", err)
	}
	stdout, err := runBuildCommandForTest(dir, "push", "--json")
	if err != nil {
		t.Fatalf("push: %v\n%s", err, stdout)
	}
	var env output.Envelope
	if err := json.Unmarshal([]byte(stdout), &env); err != nil {
		t.Fatal(err)
	}
	if cliObjectMap(env.Push)["backend"] != "file" || cliObjectMap(env.Target)["path"] != "build/Book.xlsm" {
		t.Fatalf("unexpected push result: %s", stdout)
	}
	if current, err := os.ReadFile(workbook); err != nil || bytes.Equal(current, before) {
		t.Fatalf("workbook was not rebuilt: %v", err)
	}
	backup, err := os.ReadFile(filepath.Join(dir, stringValueFromMap(cliObjectMap(env.Backup), "path")))
	if err != nil || !bytes.Equal(backup, before) {
		t.Fatalf("backup differed from the pre-push workbook: %v", err)
	}
}

func TestPushFileBackendPublishesSavedWorkbook(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	writePushSourceTree(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	stubClosedWorkbook(t)

	stdout, err := runBuildCommandForTest(dir, "--json", "push", "--backend", "file", "--preserve-designer")
	if err != nil {
		t.Fatalf("push --backend file: %v\n%s", err, stdout)
	}
	var env output.Envelope
	if err := json.Unmarshal([]byte(stdout), &env); err != nil {
		t.Fatal(err)
	}
	push := cliObjectMap(env.Push)
	if push["backend"] != "file" || push["target"] != "saved_workbook" || push["vbe_validation"] != "not_performed" {
		t.Fatalf("push authority = %#v", push)
	}
	if target := cliObjectMap(env.Target); target["kind"] != "file" {
		t.Fatalf("target = %#v, want kind=file", target)
	}
	if !jsonHasWarningCode(t, stdout, "vbe_validation_skipped") {
		t.Fatalf("missing vbe_validation_skipped warning: %s", stdout)
	}
	if env.Backup == nil {
		t.Fatal("default push did not record a backup")
	}
	if _, err := os.Stat(filepath.Join(dir, ".xlflow", "state", "push.json")); err != nil {
		t.Fatalf("push state not written: %v", err)
	}
	stateBody, err := os.ReadFile(filepath.Join(dir, ".xlflow", "state", "push.json"))
	if err != nil {
		t.Fatal(err)
	}
	var state struct {
		Fingerprint struct {
			PreserveDesigner bool `json:"preserve_designer"`
		} `json:"fingerprint"`
	}
	if err := json.Unmarshal(stateBody, &state); err != nil || !state.Fingerprint.PreserveDesigner {
		t.Fatalf("push state did not record Designer preservation: state=%+v err=%v", state, err)
	}
}

func TestPushFileBackendChangedOnlySkips(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	writePushSourceTree(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	stubClosedWorkbook(t)

	if stdout, err := runBuildCommandForTest(dir, "--json", "push", "--backend", "file", "--changed-only"); err != nil {
		t.Fatalf("first push: %v\n%s", err, stdout)
	}
	stdout, err := runBuildCommandForTest(dir, "--json", "push", "--backend", "file", "--changed-only")
	if err != nil {
		t.Fatalf("second push: %v\n%s", err, stdout)
	}
	var env output.Envelope
	if err := json.Unmarshal([]byte(stdout), &env); err != nil {
		t.Fatal(err)
	}
	source := cliObjectMap(env.Source)
	if source["changed"] != false {
		t.Fatalf("unchanged push reported changed: %s", stdout)
	}
	if env.Backup != nil {
		t.Fatalf("skipped push created a backup: %s", stdout)
	}
}

func TestPushFileBackendRejectsOpenWorkbook(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	writePushSourceTree(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	lock := filepath.Join(dir, "build", "~$Book.xlsm")
	if err := os.WriteFile(lock, []byte{}, 0o644); err != nil {
		t.Fatal(err)
	}
	before, err := os.ReadFile(filepath.Join(dir, "build", "Book.xlsm"))
	if err != nil {
		t.Fatal(err)
	}

	stdout, err := runBuildCommandForTest(dir, "--json", "push", "--backend", "file")
	if err == nil || output.ExitCode(err) != output.ExitConfig || jsonErrorCode(t, stdout) != "push_workbook_open" {
		t.Fatalf("stdout=%s err=%v", stdout, err)
	}
	after, readErr := os.ReadFile(filepath.Join(dir, "build", "Book.xlsm"))
	if readErr != nil || !bytes.Equal(before, after) {
		t.Fatal("workbook changed despite open-workbook rejection")
	}
}

func TestPushFileBackendRejectsActiveSession(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	writePushSourceTree(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	if err := os.MkdirAll(filepath.Join(dir, ".xlflow"), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, ".xlflow", "session.json"), []byte(`{"pid":123,"workbook_path":"build/Book.xlsm"}`), 0o644); err != nil {
		t.Fatal(err)
	}

	stdout, err := runBuildCommandForTest(dir, "--json", "push", "--backend", "file")
	if err == nil || output.ExitCode(err) != output.ExitConfig || jsonErrorCode(t, stdout) != "push_active_session" {
		t.Fatalf("stdout=%s err=%v", stdout, err)
	}
}

func TestPushFileBackendRejectsDuplicateModules(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	writePushSourceTree(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	writePackSourceModule(t, dir, filepath.Join("src", "modules", "nested", "module1.bas"), []byte("Attribute VB_Name = \"module1\"\nOption Explicit\n"))
	stubClosedWorkbook(t)

	stdout, err := runBuildCommandForTest(dir, "--json", "push", "--backend", "file")
	if err == nil || output.ExitCode(err) != output.ExitValidation || jsonErrorCode(t, stdout) != "duplicate_module_name" {
		t.Fatalf("stdout=%s err=%v", stdout, err)
	}
}

func TestPushFileBackendRejectsProtectedProject(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	writePushSourceTree(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p3_protected.bin"))
	stubClosedWorkbook(t)

	stdout, err := runBuildCommandForTest(dir, "--json", "push", "--backend", "file")
	if err == nil || output.ExitCode(err) != output.ExitValidation || jsonErrorCode(t, stdout) != "push_protected_project" {
		t.Fatalf("stdout=%s err=%v", stdout, err)
	}
}

func TestPushFileBackendRejectsNonXlsm(t *testing.T) {
	for _, extension := range []string{"xlsx", "xlam", "xlsb"} {
		t.Run(extension, func(t *testing.T) {
			dir := t.TempDir()
			writePackConfig(t, dir)
			body, err := os.ReadFile(filepath.Join(dir, "xlflow.toml"))
			if err != nil {
				t.Fatal(err)
			}
			body = bytes.ReplaceAll(body, []byte("Book.xlsm"), []byte("Book."+extension))
			if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), body, 0o644); err != nil {
				t.Fatal(err)
			}
			stdout, err := runBuildCommandForTest(dir, "--json", "push", "--backend", "file")
			if err == nil || output.ExitCode(err) != output.ExitConfig || jsonErrorCode(t, stdout) != "workbook_format_unsupported" {
				t.Fatalf("stdout=%s err=%v", stdout, err)
			}
		})
	}
}

func TestFilePushErrorCodeMapping(t *testing.T) {
	for _, tc := range []struct {
		err  error
		want string
	}{
		{filepush.ErrDuplicateModule, "duplicate_module_name"},
		{filepush.ErrLineNumberSafety, "vba_line_number_safety_failed"},
		{filepush.ErrBackup, "push_backup_failed"},
		{errors.Join(filepush.ErrPublish, errors.New("io")), "push_write_failed"},
		{errors.New("other"), "push_failed"},
	} {
		if got := filePushErrorCode(tc.err); got != tc.want {
			t.Fatalf("filePushErrorCode(%v) = %q, want %q", tc.err, got, tc.want)
		}
	}
}

func TestFilePushUserFormEngineErrorMapping(t *testing.T) {
	for _, tc := range []struct {
		name string
		err  error
		want string
	}{
		{
			name: "compiler generation unsupported",
			err:  &compiler.Error{Code: compiler.GenerationUnsupported, Form: "Login", Reason: "canonical spec required"},
			want: "push_userform_generation_unsupported",
		},
		{
			name: "vbaproject forms reference",
			err:  &vbaproject.UserFormGenerationError{Code: vbaproject.UserFormFormsReferenceRequired, Form: "Login", Reason: "Forms reference required"},
			want: "push_forms_reference_required",
		},
	} {
		t.Run(tc.name, func(t *testing.T) {
			if got := filePushErrorCode(tc.err); got != tc.want {
				t.Fatalf("filePushErrorCode(%v) = %q, want %q", tc.err, got, tc.want)
			}
			if got := filePushExitCode(tc.err); got != output.ExitValidation {
				t.Fatalf("filePushExitCode(%v) = %d, want validation", tc.err, got)
			}
		})
	}
}

// The file backend does not hold the workbook lease for the whole command —
// only for the publish window — but the mutation itself is serialized with
// other workbook writers: a held lease fails the push with workbook_busy
// instead of racing a rollback or restore (ADR-0061).
func TestPushFileBackendFailsBusyOnWorkbookLease(t *testing.T) {
	dir := t.TempDir()
	writePackConfig(t, dir)
	writePushSourceTree(t, dir)
	writePackTemplate(t, dir, readPackFixture(t, "testdata", "corpus", "p1_compiled.bin"))
	stubClosedWorkbook(t)
	manager, err := coordination.NewManager(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	workbookIdentity, err := coordination.NewWorkbookIdentity(dir, filepath.Join(dir, "build", "Book.xlsm"))
	if err != nil {
		t.Fatal(err)
	}
	workbookLease, err := manager.Acquire(t.Context(), coordination.AcquireRequest{
		Identity: workbookIdentity, Command: "pull", OperationKind: coordination.OperationMutate,
		ResourceScope: coordination.ResourceWorkbook,
	})
	if err != nil {
		t.Fatal(err)
	}
	stdout, runErr := runPushCommandWithManager(dir, manager, "--json", "push", "--backend", "file")
	if releaseErr := workbookLease.Release(); releaseErr != nil {
		t.Fatal(releaseErr)
	}
	if runErr == nil || output.ExitCode(runErr) != output.ExitEnvironment || jsonErrorCode(t, stdout) != "workbook_busy" {
		t.Fatalf("file push under held workbook lease: stdout=%s err=%v", stdout, runErr)
	}
}

func runPushCommandWithManager(dir string, manager *coordination.Manager, args ...string) (string, error) {
	stdout := new(bytes.Buffer)
	a := &app{cwd: dir, stdout: stdout, stderr: new(bytes.Buffer), stdoutTerminal: func() bool { return false }, coordination: manager}
	root := a.rootCommand()
	root.SetArgs(args)
	err := root.Execute()
	return stdout.String(), err
}
