package lint

import (
	"bytes"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestLintConstantAssignmentsAndInvalidArrayBounds(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Const Limit As Long = 2
Public Sub Run()
  Const LocalLimit As Long = Limit + 1
  Dim bad(5 To 2) As Long
  Dim badConst(0 To LocalLimit - 4) As Long
  Dim good(0 To Limit) As Long
  Limit = 3
  LocalLimit = 4
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 2 {
		t.Fatalf("VB060 = %#v, want 2", got)
	}
	if got := issuesByCode(issues, "VB061"); len(got) != 2 {
		t.Fatalf("VB061 = %#v, want 2", got)
	}
}

func TestLintArrayBoundsRemainConservativeForDynamicExpressions(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Sub Run(ByVal lower As Long, ByVal upper As Long)
  Dim values(lower To upper) As Long
  Dim dynamicValue() As Long
  ReDim dynamicValue(lower To upper)
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB061"); len(got) != 0 {
		t.Fatalf("dynamic bounds produced VB061: %#v", got)
	}
}

func TestLintArrayShapeResolvesEnumAndShadowingWithOptionBase(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Option Base 1
Public Const Lower As Long = 3
Public Enum Modes
  ModeBad = (4)
End Enum
Public Sub Run()
  Dim Lower As Long
  Dim good(ModeBad To 5) As Long
  Dim bad(0) As Long
  Lower = 2
  ModeBad = 5
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 1 {
		t.Fatalf("shadowed module Const must remain writable while enum assignment is rejected: %#v", got)
	}
	if got := issuesByCode(issues, "VB061"); len(got) != 1 {
		t.Fatalf("Option Base 1 should make Dim bad(0) impossible: %#v", got)
	}
}

func TestLintArrayBoundsRespectProcedureShadowing(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Const Lower As Long = 3
Public Sub Run()
  Dim Lower As Long
  Dim values(Lower To 1) As Long
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB061"); len(got) != 0 {
		t.Fatalf("local scalar must shadow module Const in array bounds: %#v", got)
	}
}

func TestLintArrayShapeRulesCannotBeInlineSuppressed(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Const Limit As Long = 2
Public Sub Run()
  Dim bad(3 To 1) As Long ' xlflow:disable-line VB061
  Limit = 3 ' xlflow:disable-line VB060
End Sub
`)
	result, err := (Linter{RootDir: dir, Config: config.Default()}).RunResult()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(result.Issues, "VB060"); len(got) != 1 {
		t.Fatalf("VB060 was suppressible: %#v", result.Issues)
	}
	if got := issuesByCode(result.Issues, "VB061"); len(got) != 1 {
		t.Fatalf("VB061 was suppressible: %#v", result.Issues)
	}
	if !hasWarning(result.Warnings, "unsupported_inline_suppression_rule", "VB060") || !hasWarning(result.Warnings, "unsupported_inline_suppression_rule", "VB061") {
		t.Fatalf("missing unsupported suppression warnings: %#v", result.Warnings)
	}
}

func TestLintConstantAssignmentUsesProjectVisibleConstants(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "Constants.bas", `Option Explicit
Public Const ProjectLimit As Long = 2
`)
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Sub Run()
  ProjectLimit = 3
  Constants.ProjectLimit = 4
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 2 {
		t.Fatalf("project Const assignment was not diagnosed: %#v", got)
	}
}

func TestLintConstantAssignmentDoesNotCrossPrivateModuleBoundary(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "PrivateConstants.bas", `Option Explicit
Private Const PrivateLimit As Long = 2
`)
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Sub Run()
  PrivateLimit = 3
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 0 {
		t.Fatalf("private module Const leaked into another module: %#v", got)
	}
}

func TestLintConstantAssignmentRemainsConservativeForAmbiguousProjectNames(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "ConstantsA.bas", `Option Explicit
Public Const ProjectLimit As Long = 2
`)
	writeLintModule(t, dir, "ConstantsB.bas", `Option Explicit
Public Const ProjectLimit As Long = 3
`)
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Sub Run()
  ProjectLimit = 4
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 0 {
		t.Fatalf("ambiguous project Const must remain unresolved: %#v", got)
	}
}

func TestLintConstantAssignmentRecognizesBuiltinConstants(t *testing.T) {
	t.Parallel()
	if runIsolatedBuiltinAssignmentFixture(t) {
		return
	}
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Sub Run()
  vbCrLf = "x"
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 1 {
		t.Fatalf("builtin Const assignment was not diagnosed: %#v", issues)
	}
}

func TestLintConstantAssignmentRecognizesQualifiedConstants(t *testing.T) {
	t.Parallel()
	if runIsolatedBuiltinAssignmentFixture(t) {
		return
	}
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Public Const Limit As Long = 2
Public Enum Modes
  ModeBad = 1
End Enum
Public Sub Run()
  Main.Limit = 3
  Modes.ModeBad = 2
  VBA.vbCrLf = "x"
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 3 {
		t.Fatalf("qualified Const assignments = %#v, want 3", got)
	}
}

// runIsolatedBuiltinAssignmentFixture reruns the original parallel fixture with
// an empty private runtime directory. Environment changes stay in the child;
// neither shared defaults nor production resolver inputs are modified.
func runIsolatedBuiltinAssignmentFixture(t *testing.T) bool {
	t.Helper()
	const isolated = "XLFLOW_TEST_BUILTIN_ASSIGNMENT_ISOLATED"
	if os.Getenv(isolated) == t.Name() {
		return false
	}
	executable, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	command := exec.CommandContext(t.Context(), executable, "-test.run=^"+t.Name()+"$", "-test.count=1", "-test.v")
	for _, entry := range os.Environ() {
		key, _, _ := strings.Cut(entry, "=")
		if !strings.EqualFold(key, typedb.EnvDir) && !strings.EqualFold(key, isolated) {
			command.Env = append(command.Env, entry)
		}
	}
	command.Env = append(command.Env, typedb.EnvDir+"="+t.TempDir(), isolated+"="+t.Name())
	output, err := command.CombinedOutput()
	if err != nil {
		t.Fatalf("isolated builtin fixture failed: %v\n%s", err, output)
	}
	if !strings.Contains(string(output), "--- PASS: "+t.Name()) {
		t.Fatalf("child did not execute fixture:\n%s", output)
	}
	return true
}

func TestBuiltinConstantAssignmentFixturesIgnoreAmbientCollision(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`{"constants":[{"name":"vbCrLf","library":"VBA","enum_group":"SyntheticAlternateGroup","kind":"constant","type":"String","value":"synthetic collision control"}]}`)
	if err := os.WriteFile(filepath.Join(dir, "synthetic.json"), body, 0600); err != nil {
		t.Fatal(err)
	}
	references, err := typedb.LoadForRuntime(dir)
	if err != nil {
		t.Fatal(err)
	}
	candidates := 0
	for _, constant := range references.DB.AllConstantsList() {
		if strings.EqualFold(constant.Name, "vbCrLf") {
			candidates++
		}
	}
	if candidates != 2 {
		t.Fatalf("collision control has %d candidates, want 2", candidates)
	}
	executable, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	// Run the original parallel tests unchanged in a child with controlled
	// ambient data; t.Setenv in an ancestor would forbid their t.Parallel calls.
	command := exec.CommandContext(t.Context(), executable, "-test.run=^TestLintConstantAssignmentRecognizes(Builtin|Qualified)Constants$", "-test.count=1", "-test.v")
	for _, entry := range os.Environ() {
		key, _, _ := strings.Cut(entry, "=")
		if !strings.EqualFold(key, typedb.EnvDir) {
			command.Env = append(command.Env, entry)
		}
	}
	command.Env = append(command.Env, typedb.EnvDir+"="+dir)
	output, err := command.CombinedOutput()
	if err != nil {
		t.Fatalf("builtin tests depended on ambient collision: %v\n%s", err, output)
	}
	for _, name := range []string{"TestLintConstantAssignmentRecognizesBuiltinConstants", "TestLintConstantAssignmentRecognizesQualifiedConstants"} {
		if !strings.Contains(string(output), "--- PASS: "+name) {
			t.Fatalf("child did not execute %s:\n%s", name, output)
		}
	}
	after, err := os.ReadFile(filepath.Join(dir, "synthetic.json"))
	if err != nil || !bytes.Equal(after, body) {
		t.Fatalf("ambient collision fixture changed: %v", err)
	}
	entries, err := os.ReadDir(dir)
	if err != nil || len(entries) != 1 {
		t.Fatalf("ambient collision directory changed: %v, %v", entries, err)
	}
}

func TestLintConstantAssignmentRecognizesMeConstants(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	_ = dir
	issues, err := (Linter{RootDir: dir, Config: config.Default(), ModuleKind: "class"}).LintSource("Widget.cls", []byte(`Option Explicit
Private Const Limit As Long = 2
Public Sub Run()
  Me.Limit = 3
End Sub
`))
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 1 {
		t.Fatalf("Me Const assignment = %#v, want 1", got)
	}
}

func TestLintConstantAssignmentIgnoresWritableExcelPropertyChains(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	source := `Option Explicit
Public Const Hidden As Long = 1
Public Enum Modes
  ModeBad = 1
End Enum
Public Sub Test(ByVal ws As Worksheet)
  ws.Rows(1).Hidden = True
  ws.Rows(1).Hidden = False
  ws.Columns(1).Hidden = False
  With ws.Rows(1)
    .Hidden = False
  End With

  Dim receiver As Object
  With receiver
    .Modes.ModeBad = 2
  End With

  Dim rng As Range
  Set rng = ws.Rows(1)
  rng.Hidden = False
End Sub
`
	writeLintModule(t, dir, "Main.bas", source)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB060"); len(got) != 0 {
		t.Fatalf("writable Excel property assignments produced VB060: %#v", got)
	}

	classSource := `Option Explicit
Private Const Limit As Long = 2
Public Sub Run()
  Me.Limit = 3
End Sub
`
	classIssues, err := (Linter{RootDir: dir, Config: config.Default(), ModuleKind: "class"}).LintSource("Widget.cls", []byte(classSource))
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(classIssues, "VB060"); len(got) != 1 || got[0].Symbol != "Me.Limit" {
		t.Fatalf("Me Const assignment = %#v, want one VB060 for Me.Limit", got)
	}
}

func TestLintArrayShapeDoesNotTreatProcedureParametersAsDeclarationBounds(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Option Explicit
Private Function Build(ParamArray keyItems() As Variant) As Variant
  Build = Empty
End Function

Private Sub Probe(ByVal lower As Long, ByVal upper As Long)
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: config.Default()}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB061"); len(got) != 0 {
		t.Fatalf("procedure parameter lists must not produce VB061: %#v", got)
	}
}
