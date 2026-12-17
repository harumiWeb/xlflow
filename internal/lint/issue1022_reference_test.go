package lint

import (
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
)

func TestIssue1022Baseline(t *testing.T) {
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
	t.Logf("VB029: %+v", issuesByCode(issues, "VB029"))
}
