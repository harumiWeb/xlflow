package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/lint"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestLintCommandVB045(t *testing.T) {
	t.Setenv(typedb.EnvDir, t.TempDir())
	for _, tc := range []struct {
		name, body string
		column     int
	}{
		{"explicit", "    Call r.Find(After:=dst)", 10},
		{"unicode", "    r.Find What:=\"\u65e5\U0001f600\": Call r.Find(After:=dst)", 30},
		{"nested", "    r.Find What:=r.Find(After:=dst)", 18},
		{"multi", "    r.Find What:=1: Call r.Find(After:=dst)", 26},
		{"continuation", "    Call _\n        r.Find(After:=dst)", 9},
		{"inline call", "    If True Then Call r.Find(After:=dst)", 23},
		{"other argument rule", "    Dim values() As Variant\n    TakeObject values", 0},
		{"valid", "    r.Find After:=dst, What:=1\n    Call r.Find(1, , 1)", 0},
		{"uncertain", "    late.Find After:=dst\n    r.ClearFormats 1\n    With r\n        .Find After:=dst\n    End With", 0},
		{"inactive", "    #If False Then\n    r.Find\n    #End If", 0},
	} {
		t.Run(tc.name, func(t *testing.T) {
			dir := writeCLIWarningLintProject(t, "")
			source := "Attribute VB_Name = \"Main\"\nOption Explicit\nSub Run(ByVal r As Excel.Range, ByVal dst As Excel.Range, ByVal late As Object)\n" + tc.body + "\nEnd Sub\n"
			if err := os.WriteFile(filepath.Join(dir, "src", "modules", "Main.bas"), []byte(source), 0o644); err != nil {
				t.Fatal(err)
			}
			other := "Attribute VB_Name = \"Other\"\nOption Explicit\nPublic Sub TakeObject(ByVal target As Object)\nEnd Sub\n"
			if err := os.WriteFile(filepath.Join(dir, "src", "modules", "Other.bas"), []byte(other), 0o644); err != nil {
				t.Fatal(err)
			}
			got, err := runArgumentLint(t, dir)
			if tc.column == 0 {
				if err != nil || len(got.Issues) != 0 {
					t.Fatalf("unexpected lint failure %v: %+v", err, got)
				}
				return
			}
			if output.ExitCode(err) != output.ExitValidation || got.Status != "failed" || len(got.Issues) != 1 {
				t.Fatalf("want one blocking issue, got %v: %+v", err, got)
			}
			i := got.Issues[0]
			line := 4 + strings.Count(tc.body, "\n")
			if i.Code != "VB045" || i.Severity != "error" || i.File != "src/modules/Main.bas" || i.Line != line || i.Column != tc.column || i.EndLine != line || i.EndColumn != tc.column+18 || i.Message != "Missing required argument(s): What." {
				t.Fatalf("issue = %+v", i)
			}
		})
	}
}

type argumentLintResult struct {
	Issues []lint.Issue
	Status string
}

func runArgumentLint(t *testing.T, dir string) (argumentLintResult, error) {
	t.Helper()
	var stdout bytes.Buffer
	a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}, stdoutTerminal: func() bool { return false }, stderrTerminal: func() bool { return false }}
	root := a.rootCommand()
	root.SetArgs([]string{"--json", "lint"})
	err := root.Execute()
	var got argumentLintResult
	if e := json.Unmarshal(stdout.Bytes(), &got); e != nil {
		t.Fatal(e, stdout.String())
	}

	return got, err
}

func TestLintCommandVB045Workspace(t *testing.T) {
	t.Setenv(typedb.EnvDir, t.TempDir())
	const caller = "Private Sub Probe()\n    Call Replace(1,2,3,4,5,6,7,8)\nEnd Sub"
	const shadow = "Public Sub Replace(ParamArray args() As Variant)\nEnd Sub"
	const octal = "Sub Probe(Optional ByVal n As Long = &O10)\n    Dim result As Long\n    result = Len(1, 2)\n    Debug.Print result\nEnd Sub"
	for _, tc := range []struct {
		name, callerDir, body, production, test, want string
	}{
		{"test shadow", "tests", caller, "", shadow, ""},
		{"source shadow", "src/modules", caller, shadow, "", ""},
		{"source visible to tests", "tests", caller, shadow, "", ""},
		{"test invisible to source", "src/modules", caller, "", shadow, "Replace expects at most 6"},
		{"private test declaration", "tests", caller, "", strings.Replace(shadow, "Public", "Private", 1), "Replace expects at most 6"},
		{"builtin in tests", "tests", caller, "", "", "Replace expects at most 6"},
		{"ambiguous", "tests", caller, "Public Sub Replace(ByVal value As Long)\nEnd Sub", shadow, ""},
		{"conditional", "tests", caller, "", "#If Win64 Then\nPublic Sub Replace(ByVal value As Long)\nEnd Sub\n#End If", ""},
		{"octal default", "src/modules", octal, "", "", "Len expects at most 1"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			dir := writeCLIWarningLintProject(t, "")

			writeArgumentModule(t, dir, tc.callerDir, "Caller", tc.body)
			writeArgumentModule(t, dir, "src/modules", "Production", tc.production)
			writeArgumentModule(t, dir, "tests", "Other", tc.test)
			got, err := runArgumentLint(t, dir)
			if tc.want == "" {
				if err != nil || len(got.Issues) != 0 {
					t.Fatalf("unexpected diagnostics: %v %+v", err, got)
				}
				return
			}
			if output.ExitCode(err) != output.ExitValidation || len(got.Issues) != 1 || got.Issues[0].Code != "VB045" || got.Issues[0].File != tc.callerDir+"/Caller.bas" || !strings.Contains(got.Issues[0].Message, tc.want) {
				t.Fatalf("want %s, got %v %+v", tc.want, err, got)
			}
		})
	}
}

func TestLintCommandVB045IncompleteTestSignature(t *testing.T) {
	t.Setenv(typedb.EnvDir, t.TempDir())
	dir := writeCLIWarningLintProject(t, "")
	writeArgumentModule(t, dir, "tests", "Other", "Public Sub Replace(ByVal bad As Long, )\nEnd Sub")
	writeArgumentModule(t, dir, "tests", "Caller", "Private Sub Probe()\n    Call Replace(1,2,3,4,5,6,7,8)\n    Call Mid(1,2,3,4)\nEnd Sub")
	got, err := runArgumentLint(t, dir)
	if output.ExitCode(err) != output.ExitValidation || len(got.Issues) != 2 || got.Issues[0].Code != "VB045" || got.Issues[0].Line != 5 || got.Issues[1].Code != "VB014" {
		t.Fatalf("want only Mid and the parse error, got %v %+v", err, got)
	}
}

func TestLintCommandVB045DeclarationRecovery(t *testing.T) {
	t.Setenv(typedb.EnvDir, t.TempDir())
	const src = "src/modules"
	const good = "Public Sub TakeOne(ByVal x As Long)\nEnd Sub"
	const broken = "Public Sub TakeOne(ByVal bad As Long, )\nEnd Sub"
	const numeric = "Private Sub Numeric(Optional ByVal n As Long = &O10)\nEnd Sub"
	const call = "Call TakeOne(1,2)"
	for _, tc := range []struct {
		name, callerDir, otherDir, body, decl string
		parseError                            bool
		wantLine                              int
	}{
		{"source", src, src, call, broken, true, 0},
		{"qualified", src, src, "Call Other.TakeOne(1,2)", broken, true, 0},
		{"shadow from tests", "tests", src, "Call Replace(1,2,3,4,5,6,7,8)", strings.Replace(broken, "TakeOne", "Replace", 1), true, 0},
		{"test numeric", "tests", "tests", call, good + "\n" + numeric, false, 4},
		{"source numeric", src, src, call, good + "\n" + numeric, false, 4},
		{"numeric signature", "tests", "tests", call, "Public Sub TakeOne(Optional ByVal n As Long = &O10)\nEnd Sub", false, 4},
		{"mixed declarations", "tests", "tests", "Call Broken(1,2)\n    " + call, strings.Replace(broken, "TakeOne", "Broken", 1) + "\n" + good, true, 5},
	} {
		t.Run(tc.name, func(t *testing.T) {
			dir := writeCLIWarningLintProject(t, "")
			writeArgumentModule(t, dir, tc.otherDir, "Other", tc.decl)
			writeArgumentModule(t, dir, tc.callerDir, "Caller", "Private Sub Probe()\n    "+tc.body+"\nEnd Sub")
			got, err := runArgumentLint(t, dir)
			if output.ExitCode(err) != output.ExitValidation {
				t.Fatalf("want validation failure, got %v %+v", err, got)
			}
			var parseError bool
			var line int
			for _, issue := range got.Issues {
				switch issue.Code {
				case "VB014":
					parseError = true
				case "VB045":
					if line != 0 || issue.File != tc.callerDir+"/Caller.bas" || !strings.Contains(issue.Message, "TakeOne expects at most 1") {
						t.Fatalf("unexpected issue %+v", issue)
					}
					line = issue.Line
				default:
					t.Fatalf("unexpected issue %+v", issue)
				}
			}
			if parseError != tc.parseError || line != tc.wantLine {
				t.Fatalf("want parse error %v and VB045 line %d, got %+v", tc.parseError, tc.wantLine, got)
			}
		})
	}
}

func writeArgumentModule(t *testing.T, dir, folder, name, body string) {
	t.Helper()
	if body == "" {
		return
	}
	path := filepath.Join(dir, folder, name+".bas")
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, []byte("Attribute VB_Name = \""+name+"\"\nOption Explicit\n"+body+"\n"), 0o644); err != nil {
		t.Fatal(err)
	}
}
