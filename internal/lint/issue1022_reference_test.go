package lint

import (
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
)

func TestIssue1022IncompleteSourcePreservesAssignmentDetection(t *testing.T) {
	issues, err := (Linter{Config: config.Default()}).LintSource("Main.bas", []byte(`Option Explicit
Public Sub Example()
    Dim x As Variant
    x = fmShowDropButtonAlways
    x = UndefinedConstXYZ
    Debug.Print AlsoUndefined
    y = 1
End Sub
`))
	if err != nil {
		t.Fatal(err)
	}
	got := issuesByCode(issues, "VB029")
	if len(got) != 1 || got[0].Symbol != "y" {
		t.Fatalf("incomplete source=%+v", got)
	}
}
