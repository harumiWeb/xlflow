package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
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
			var stdout bytes.Buffer
			a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}, stdoutTerminal: func() bool { return false }, stderrTerminal: func() bool { return false }}
			root := a.rootCommand()
			root.SetArgs([]string{"--json", "lint"})
			err := root.Execute()
			var got struct {
				Issues []lint.Issue
				Status string
			}
			if e := json.Unmarshal(stdout.Bytes(), &got); e != nil {
				t.Fatal(e, stdout.String())
			}
			if tc.column == 0 {
				if err != nil || len(got.Issues) != 0 {
					t.Fatalf("unexpected lint failure %v: %s", err, stdout.String())
				}
				return
			}
			if output.ExitCode(err) != output.ExitValidation || got.Status != "failed" || len(got.Issues) != 1 {
				t.Fatalf("want one blocking issue, got %v: %s", err, stdout.String())
			}
			i := got.Issues[0]
			if i.Code != "VB045" || i.Severity != "error" || i.File != "src/modules/Main.bas" || i.Line != 4 || i.Column != tc.column || i.EndLine != 4 || i.EndColumn != tc.column+18 || i.Message != "Missing required argument(s): What." {
				t.Fatalf("issue = %+v", i)
			}
		})
	}
}
